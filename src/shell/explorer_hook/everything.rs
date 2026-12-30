//! voidtools Everything result list: rows read out of Everything's own `SysListView32` in its
//! address space, because the frame is nobody's Shell window.
//!
//! INVARIANT: no `Shell.Windows()` entry and no Shell view exist for an Everything frame, and the
//! list's items carry no `ItemIndex` and no path. A search also spans folders, so no folder can be
//! assumed for a bare name; the row's own cells are the only witness (see `row_file`).
//!
//! Rows are read with the list's own `LVM_*` messages through the shared cross-process reader in
//! `src/shell/explorer_hook/list_view.rs` (page, messages, and cost are documented there).
//!
//! GOTCHA: never read this list through UI Automation — reported to hang Everything and leave it
//! holding gigabytes. Every UIA road checks for the Everything frame first: `the_everything_frame_of`
//! in `uia_item_from_point` / `uia_item_from_focus` (`src/shell/explorer_hook/ui_elements.rs`) and
//! `the_file_view_holds_the_keyboard`, plus the `Listing::Everything` arm of
//! `focus_items::selected_file_in_view`.

use super::*;
use windows::Win32::UI::WindowsAndMessaging::{
    GetGUIThreadInfo, GetWindowThreadProcessId, GUITHREADINFO,
};

/// The Everything root frame `window` stands in, when Everything previews are enabled.
///
/// ORDER: called before any UI Automation ask on the pointer/focus roads, so the answer never enters
/// a walk that must not be made in this window (see module doc). Ask = `the_frame_of` (one
/// `GetAncestor`) + `app::seam::an_everything_is_previewed` (published switch + class compare).
pub(super) fn the_everything_frame_of(window: HWND) -> Option<isize> {
    let frame = crate::shell::window_classes::the_frame_of(window);
    crate::app::seam::an_everything_is_previewed(frame).then_some(frame.0 as isize)
}

/// One row of the Everything list under `frame`, read by list index.
/// UNIT: `index` is zero-based as the list numbers rows; `HoveredItem::index` is one-based and must
/// be decremented first (see `item_path`).
pub(super) fn row_of(resolver: &mut ItemResolver, frame: isize, index: i32) -> Option<ListViewRow> {
    let list = the_list_in(HWND(frame as *mut core::ffi::c_void))?;
    row_of_list(resolver, list, index)
}

/// The row a screen point is on in the Everything list under `frame` (hit test + row box test in
/// `list_view.rs`).
pub(super) fn row_at(
    resolver: &mut ItemResolver,
    frame: isize,
    point: POINT,
) -> Option<ListViewRow> {
    let list = the_list_in(HWND(frame as *mut core::ffi::c_void))?;
    row_at_in_list(resolver, list, point)
}

/// The row the keyboard is on in the Everything list under `frame`: the focused row, else the first
/// selected row (`list_view::focused_row_in_list`).
pub(super) fn focused_row(resolver: &mut ItemResolver, frame: isize) -> Option<ListViewRow> {
    let list = the_list_in(HWND(frame as *mut core::ffi::c_void))?;
    focused_row_in_list(resolver, list)
}

/// Whether Everything's keyboard focus is in its result list (the focused window is the list or a
/// descendant of it), rather than its search box or another chrome control.
///
/// Called only from `the_file_view_holds_the_keyboard` for `Pin Mode → Shortcuts → In-Focus Only`: a
/// caret in Everything's search box must not read as an item focused in the listing (see
/// `PinUpdateWatch::listing_item_focused` in `src/shell/explorer_hook/pin_watch.rs`).
/// CONTRACT: `false` if the list is missing, the frame's UI thread cannot be read, `GetGUIThreadInfo`
/// fails, or `hwndFocus` is not the list or a descendant (`hwnd_is_same_or_ancestor`).
pub(super) fn the_keyboard_is_in_the_list(frame: isize) -> bool {
    let frame = HWND(frame as *mut core::ffi::c_void);
    let Some(list) = the_list_in(frame) else {
        return false;
    };

    let mut pid = 0u32;
    let thread = unsafe { GetWindowThreadProcessId(frame, Some(&mut pid)) };
    if thread == 0 {
        return false;
    }

    let mut info = GUITHREADINFO {
        cbSize: std::mem::size_of::<GUITHREADINFO>() as u32,
        ..Default::default()
    };
    if unsafe { GetGUIThreadInfo(thread, &mut info) }.is_err() {
        return false;
    }

    !info.hwndFocus.is_invalid() && hwnd_is_same_or_ancestor(info.hwndFocus, list)
}

/// The file a row's cells name, or `None`.
///
/// INVARIANT: the row's cells are the only witness. Everything holds no path beyond the columns it
/// draws (the user's arrangement): cell 0 is the name; the folder is the first later cell that is an
/// absolute path to an existing directory (size/date/count cells never are). The join is gated by
/// `normalize_media_path`: the file must exist, be a regular file, not need download, and pass
/// `is_media_file_with_facts` (enabled kind or custom preset, honoring exclusions and content).
///
/// CONTRACT: `None` for a folder, a kind nothing previews, or a row without a folder cell. Never
/// looks up a bare name in any folder: search rows span folders and the same name in two is two files.
pub(super) fn row_file(cells: &[String]) -> Option<PathBuf> {
    let name = cells.first()?.trim();
    if name.is_empty() {
        return None;
    }

    let folder = cells.iter().skip(1).find_map(|cell| {
        let cell = cell.trim();
        let path = Path::new(cell);
        (!cell.is_empty() && path.is_absolute() && path.is_dir()).then_some(path)
    })?;

    normalize_media_path(folder.join(name))
}

/// The file an Everything `item` stands for in the listing `window` was classified as: the row its
/// one-based `item.index` names (mapped to the zero-based list index) and the file that row's cells
/// name (see `row_file`).
///
/// Single entry point turning an Everything item into a path: the pointer row, keyboard row, and
/// `shell_views.rs::item_file_path` dispatch all answer through it.
pub(super) fn item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    // Re-checked here because a tick that classified an Everything window while the switch was on must
    // answer `None` once `Preview Settings → General → Enable in Everything` is turned off (see
    // `app::seam::everything_previews`).
    if !crate::app::seam::everything_previews() {
        return None;
    }

    let answer =
        row_of(resolver, window.frame, item.index? - 1).and_then(|row| row_file(&row.cells));

    // Traces the asked item against the file it named (`-` when the row names none: a folder, an
    // unshown kind, or columns without the folder path), so a pin trace tells an unanswered row from
    // an unread one. Written only when `RHP_HOOK_TRACE`/`RHP_PIN_TRACE` is set (`note_pin_click!`).
    note_pin_click!(
        "everything item  {}  -> {}",
        item.name,
        answer
            .as_deref()
            .map_or_else(|| "-".to_string(), |path| path.display().to_string()),
    );

    answer
}
