//! Q-Dir panes: listings that are nobody's Shell window; rows are read cross-process through
//! `src/shell/explorer_hook/list_view.rs` (`LVM_*` in the list's own address space).
//!
//! A frame holds four panes. Its class is `ATL:<hex address>` (e.g. `ATL:00000001401C5A80`, an ATL
//! host's class naming its window procedure's address); `window_classes::q_dir_class_matches`
//! matches the `ATL:` prefix + at least 8 hex digits because the address moves with ASLR/updates.
//! Measured on 12.83, a pane is `WTL_XSplitterWindow` x3 -> `#32770` -> three `ATL:` hosts ->
//! `SHELLDLL_DefView` -> `SysListView32`; the code relies only on `#32770` being an ancestor of the
//! list within `THE_PANE_ANCESTOR_LIMIT` (`the_pane_container`) and `SHELLDLL_DefView` ->
//! `SysListView32` being direct children of an ancestor (`a_list_under`).
//!
//! INVARIANT: the list is always resolved from the item's or point's own window, never "the first
//! list in the frame": four panes hold four lists, and the first would preview a file drawn in
//! another pane at the same place.
//!
//! `Shell.Windows()` holds nothing for these panes and rows carry no `ItemIndex`/path, so
//! `list_view` replaces the walk. A row's folder is its pane's address bar: the first visible
//! descendant whose class contains `edit` inside the same `#32770` as the list, holding the
//! absolute path that pane shows (`pane_folder_from_edit_text`). Q-Dir navigates by rewriting that
//! `Edit`, which only the memo TTL (`FOLDER_PROBE_MS`) and `ItemResolver::forget_window_views` see.
//!
//! Cell 0 is the shell display name, carrying the extension only while Windows shows extensions;
//! an extensionless name falls back to the sole media file of that stem
//! (`src/shell/explorer_hook/file_dialog.rs::item_path_in_folder`).

use windows::core::PCWSTR;
use windows::Win32::UI::WindowsAndMessaging::{
    EnumChildWindows, FindWindowExW, GetGUIThreadInfo, GetParent, GetWindowThreadProcessId,
    SendMessageTimeoutW, GUITHREADINFO, SMTO_ABORTIFHUNG, SMTO_BLOCK,
};

use super::*;

/// The `#32770` a pane's rows are drawn in: walks `GetParent` up from `list` at most
/// `THE_PANE_ANCESTOR_LIMIT` times and returns the first ancestor whose class contains `#32770`
/// (ASCII-case-insensitive substring, `utf16_contains_ascii_ignore_case`). `None` if none/invalid.
fn the_pane_container(list: HWND) -> Option<HWND> {
    let mut at = list;
    for _ in 0..THE_PANE_ANCESTOR_LIMIT {
        // SAFETY: queries the desktop about a handle it gave out; no pointer dereference.
        let parent = unsafe { GetParent(at) }.ok()?;
        if parent.is_invalid() {
            return None;
        }
        at = parent;

        let mut class_name = [0u16; 256];
        // SAFETY: writes at most class_name.len() UTF-16 units into this function's own buffer.
        let len = unsafe { GetClassNameW(at, &mut class_name) };
        if len > 0
            && crate::shell::window_classes::utf16_contains_ascii_ignore_case(
                &class_name[..len as usize],
                b"#32770",
            )
        {
            return Some(at);
        }
    }

    None
}

/// Maximum ancestors walked from a list to its `#32770` (`the_pane_container`).
/// UNIT: parent hops, 16. Measured chain on 12.83 is 5 hops (list -> `SHELLDLL_DefView` -> three
/// `ATL:` hosts -> `#32770`), well inside this bound.
const THE_PANE_ANCESTOR_LIMIT: usize = 16;

/// Folder one pane is showing, read from the address bar in the `#32770` container of its rows
/// (`the_pane_container`). Enumerates descendants (`EnumChildWindows`) and returns the first
/// visible window whose class contains `edit` whose text is an absolute existing directory
/// (`pane_folder_from_edit_text`). GOTCHA: the frame's other `ComboBox`es are history dropdowns; a
/// pane's address bar is `ComboBoxEx32` -> `ComboBox` -> `Edit` in its own `#32770`.
fn the_pane_folder(list: HWND) -> Option<PathBuf> {
    struct TheSearch {
        found: Option<PathBuf>,
    }

    unsafe extern "system" fn the_address_edit(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let search = &mut *(lparam.0 as *mut TheSearch);
        if search.found.is_some() {
            return BOOL(0);
        }

        let mut class_name = [0u16; 256];
        // SAFETY: writes at most class_name.len() UTF-16 units into this callback's own buffer.
        let len = GetClassNameW(hwnd, &mut class_name);
        if len <= 0
            || !crate::shell::window_classes::utf16_contains_ascii_ignore_case(
                &class_name[..len as usize],
                b"edit",
            )
        {
            return BOOL(1);
        }

        // SAFETY: queries a window handle; no pointer dereference.
        if !IsWindowVisible(hwnd).as_bool() {
            return BOOL(1);
        }

        // GOTCHA: send `WM_GETTEXT` (0x000D), not `GetWindowTextW`: the address bar is another
        // process's control and Q-Dir keeps its text in the control, not in the window title;
        // `GetWindowTextW` reads the desktop's copy of a foreign window's title and returns empty
        // for a foreign control. `SendMessageTimeoutW` bounds the cross-process read so a busy pane
        // answers nothing instead of stalling the tick.
        let mut text = [0u16; 1024];
        let mut answer = 0usize;
        // UNIT: `wParam` = max UTF-16 units copied (`text.len()` = 1024); `sent.0 == 0` means
        // timeout or zero chars copied -> skip this Edit.
        // SAFETY: WM_GETTEXT args match (max chars, writable UTF-16 buffer in this frame); the
        // timeout bounds the cross-process send.
        let sent = unsafe {
            SendMessageTimeoutW(
                hwnd,
                0x000D,
                windows::Win32::Foundation::WPARAM(text.len()),
                LPARAM(text.as_mut_ptr() as isize),
                SMTO_BLOCK | SMTO_ABORTIFHUNG,
                THE_ADDRESS_BAR_MS,
                Some(&mut answer),
            )
        };
        if sent.0 == 0 {
            return BOOL(1);
        }

        let len = answer.min(text.len());
        let text = String::from_utf16_lossy(&text[..len]);
        let Some(folder) = pane_folder_from_edit_text(&text) else {
            return BOOL(1);
        };

        search.found = Some(folder);
        BOOL(0)
    }

    let container = the_pane_container(list)?;
    let mut search = TheSearch { found: None };
    // SAFETY: `the_address_edit` is this module's extern "system" fn; `search` lives on this
    // stack frame for the synchronous enumeration.
    unsafe {
        let _ = EnumChildWindows(
            container,
            Some(the_address_edit),
            LPARAM(&mut search as *mut TheSearch as isize),
        );
    }

    search.found
}

/// Timeout for one address-bar `WM_GETTEXT` (`SendMessageTimeoutW`).
/// UNIT: ms, 250. Separate from `list_view::ANSWER_MS` (also 250) because the failures differ: a
/// list that will not answer cannot be read at all, while a bar that will not answer only means
/// this pane's folder is unknown — the rows still exist and the read retries once the
/// `FOLDER_PROBE_MS` (200 ms) memo of the `None` answer expires (see `pane_folder`).
const THE_ADDRESS_BAR_MS: u32 = 250;

/// Folder an address bar's text names: `Some` iff the trimmed text is an absolute existing
/// directory (`Path::is_absolute` + `is_dir`). Everything else (`&Abbrechen`, `https://...`, bare
/// relative names while typing, empty, `C:`) is `None`.
pub(super) fn pane_folder_from_edit_text(text: &str) -> Option<PathBuf> {
    let text = text.trim();
    if text.is_empty() {
        return None;
    }

    let path = Path::new(text);
    if !path.is_absolute() || !path.is_dir() {
        return None;
    }

    Some(path.to_path_buf())
}

/// Folder the pane holding `list` is showing, memoized against the list HWND for
/// `FOLDER_PROBE_MS` (`DialogFolderMemo::frame` stores the list key, not a frame).
///
/// WHY keyed by list: a frame has four panes and four folders; a frame-keyed answer would join a
/// row of one pane onto another pane's folder. The read walks another process's windows, so it is
/// cached; Q-Dir navigates by rewriting its address `Edit` rather than moving windows, so only the
/// TTL and `ItemResolver::forget_window_views` (`src/shell/explorer_hook/resolver.rs`) see a
/// change. CONTRACT: a failed read (`None`) is memoized too, for the same TTL.
pub(super) fn pane_folder(resolver: &mut ItemResolver, list: HWND) -> Option<PathBuf> {
    let list_key = list.0 as isize;

    let kept = resolver
        .pane_folder
        .as_ref()
        .filter(|memo| {
            memo.frame == list_key
                && memo.read_at.elapsed() < Duration::from_millis(FOLDER_PROBE_MS)
        })
        .map(|memo| memo.answer.clone());
    if let Some(answer) = kept {
        return answer;
    }

    let answer = the_pane_folder(list);
    resolver.pane_folder = Some(DialogFolderMemo {
        frame: list_key,
        answer: answer.clone(),
        read_at: Instant::now(),
    });

    answer
}

/// File a row's cells name in the pane's `folder`, or `None`.
/// CONTRACT: cell 0 trimmed is the name; later cells are date/kind and never a folder. An absolute
/// cell 0 goes through `normalize_media_path` (must exist, be a regular file, not a cloud
/// placeholder, and pass the preview gate); anything else goes through `item_path_in_folder`
/// (refuses folder rows, gates on `normalize_media_path`, and resolves an extensionless name only
/// to the sole media file of that stem).
pub(super) fn row_file_in_folder(cells: &[String], folder: &Path) -> Option<PathBuf> {
    let name = cells.first()?.trim();
    if name.is_empty() {
        return None;
    }

    if Path::new(name).is_absolute() {
        return normalize_media_path(PathBuf::from(name));
    }

    item_path_in_folder(folder, name)
}

/// File for a Q-Dir row: converts the one-based `HoveredItem::index` to a zero-based list row
/// (`item.index? - 1`, `list_view::row_of_list`), reads the row from the pane's list resolved from
/// `window.drawn_in` (fallback `item.native_window`, both via `the_q_dir_list_of`), and joins cell
/// 0 onto the pane's address-bar folder (`row_file_in_folder`).
///
/// CONTRACT: gated on `src/app/seam.rs::q_dir_previews()` here as well as at classification, so a
/// tick classified while the switch was on answers nothing after it is turned off. Logs one
/// `q-dir item ...` click-trace line via `note_pin_click!` (`-` when unanswered).
pub(super) fn item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    // CONTRACT: switch re-checked here, not only at classification (`a_q_dir_is_previewed`).
    if !crate::app::seam::q_dir_previews() {
        return None;
    }

    // Pane list's window: `window.drawn_in` (item's pointer leaf) when known, else the row's own
    // list window `item.native_window`; `the_q_dir_list_of` walks up to the pane's list.
    let drawn_in = if window.drawn_in != 0 {
        window.drawn_in
    } else {
        item.native_window
    };
    let list = the_q_dir_list_of(HWND(drawn_in as *mut core::ffi::c_void))?;
    let folder = pane_folder(resolver, list)?;
    let answer = row_of_list(resolver, list, item.index? - 1)
        .and_then(|row| row_file_in_folder(&row.cells, &folder));

    // Trace row name, pane folder and answer (`-` for the ordinary no-answer cases: folder row,
    // unknown name, non-previewable kind).
    note_pin_click!(
        "q-dir item  {}  in {}  -> {}",
        item.name,
        folder.display(),
        answer
            .as_deref()
            .map_or_else(|| "-".to_string(), |path| path.display().to_string()),
    );

    answer
}

/// List of the pane holding the keyboard in the Q-Dir frame `hwnd` belongs to, or `None`.
///
/// A pane holds the keyboard itself: Q-Dir sets the pane's own `SysListView32` as the focused
/// window of its UI thread (`GUITHREADINFO::hwndFocus`, read for that thread via
/// `GetGUIThreadInfo`). GOTCHA: `GetFocus` only answers for the calling thread's queue, so it
/// cannot be used on Q-Dir's UI thread. GOTCHA: other panes keep their last selected row (drawn
/// grey/inactive; measured on 12.83: `active` and `focus` both name the focused pane's list while
/// other panes still have a selected row), so selection cannot identify the keyboard's pane.
/// CONTRACT: `None` when the frame is invalid, `a_q_dir_is_previewed(frame)` is off, the thread id
/// is 0, `GetGUIThreadInfo` fails, `hwndFocus` is invalid or outside `frame`, `the_q_dir_list_of`
/// finds no list, or `hwnd` is neither the list nor an ancestor/descendant of it
/// (`hwnd_is_same_or_ancestor`); callers must not fall back to another pane.
pub(super) fn focused_list(hwnd: HWND) -> Option<HWND> {
    let frame = crate::shell::window_classes::the_frame_of(hwnd);
    if frame.is_invalid() || !crate::app::seam::a_q_dir_is_previewed(frame) {
        return None;
    }

    let mut q_dir_pid = 0u32;
    // SAFETY: writes the frame's thread id into this function's own integer; no dereference.
    let thread = unsafe { GetWindowThreadProcessId(frame, Some(&mut q_dir_pid)) };
    if thread == 0 {
        return None;
    }

    let mut info = GUITHREADINFO {
        cbSize: std::mem::size_of::<GUITHREADINFO>() as u32,
        ..Default::default()
    };
    // SAFETY: `info` is a live GUITHREADINFO on this frame with cbSize set; the call only writes
    // into it.
    if unsafe { GetGUIThreadInfo(thread, &mut info) }.is_err() {
        return None;
    }

    let focus = info.hwndFocus;
    if focus.is_invalid() || crate::shell::window_classes::the_frame_of(focus) != frame {
        return None;
    }

    // `the_q_dir_list_of(focus)` accepts the focused window itself or an ancestor holding the
    // pane's list (measured on 12.83: the focus is the list itself).
    let list = the_q_dir_list_of(focus)?;

    // CONTRACT: answer only when `hwnd` is the focused pane's list or inside/around it
    // (`hwnd_is_same_or_ancestor` either direction); other panes hold no keyboard and must not be
    // read as the focused one.
    let relates = hwnd_is_same_or_ancestor(list, hwnd) || hwnd_is_same_or_ancestor(hwnd, list);

    relates.then_some(list)
}

/// `SysListView32` of the pane that owns `window`: checks `a_list_under(window)` and each
/// `GetParent` ancestor up to and including `the_frame_of(window)`.
///
/// INVARIANT: the pane is resolved from the window handed in, never from the frame: a frame holds
/// four panes, and "the first list in the frame" belongs to another pane at another place.
/// CONTRACT: `None` when `window` is invalid or its frame's Q-Dir switch is off.
pub(super) fn the_q_dir_list_of(window: HWND) -> Option<HWND> {
    // Gated on setting + class (`src/app/seam.rs::a_q_dir_is_previewed`), so nothing is read once
    // the tray's `Enable in Q-Dir` switch is off (`docs/tray.md`).
    if window.is_invalid()
        || !crate::app::seam::a_q_dir_is_previewed(crate::shell::window_classes::the_frame_of(
            window,
        ))
    {
        return None;
    }

    let frame = crate::shell::window_classes::the_frame_of(window);
    let mut at = window;
    loop {
        if let Some(list) = a_list_under(at) {
            return Some(list);
        }
        if at == frame {
            return None;
        }

        // SAFETY: queries the desktop for the parent of a handle it gave out; no pointer dereference.
        let parent = unsafe { GetParent(at) }.ok()?;
        if parent.is_invalid() {
            return None;
        }
        at = parent;
    }
}

/// List of the Q-Dir pane under `point`: `window_classes::the_window_under_the_point` returns the
/// leaf window at the point (stepping off a tooltip over a row), then `the_q_dir_list_of` walks
/// up. `None` when the window is in no Q-Dir pane.
pub(super) fn the_q_dir_list_under(point: POINT) -> Option<HWND> {
    the_q_dir_list_of(crate::shell::window_classes::the_window_under_the_point(
        point,
    ))
}

/// `SysListView32` under `ancestor` via its direct `SHELLDLL_DefView` child (`FindWindowExW`, class
/// match only). Returns it only when `is_a_list_to_read` accepts it: class `SysListView32`,
/// visible, client area at least `THE_LIST_EDGE_PX` (50 px) in both dimensions
/// (`src/shell/explorer_hook/list_view.rs`); `None` if either lookup fails or the list is rejected.
fn a_list_under(ancestor: HWND) -> Option<HWND> {
    // SAFETY: two FindWindowExW lookups by class name only; no pointer arguments are dereferenced.
    let def_view =
        unsafe { FindWindowExW(ancestor, None, w!("SHELLDLL_DefView"), PCWSTR::null()) }.ok()?;
    if def_view.is_invalid() {
        return None;
    }

    // SAFETY: as above.
    let list =
        unsafe { FindWindowExW(def_view, None, w!("SysListView32"), PCWSTR::null()) }.ok()?;
    // GOTCHA: `FindWindowExW` matches the direct child only; visibility + 50 px client area
    // (`is_a_list_to_read`) reject a hidden pane or a focus stand-in with no room to draw a row.
    is_a_list_to_read(list).then_some(list)
}
