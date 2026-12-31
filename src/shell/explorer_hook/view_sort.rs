//! Hook pacing constants and the per-folder sort order remembered from Explorer's view.
//!
//! CONTRACT: the sort is the shell view's own `GetSortColumns` answer, remembered per folder in
//! `VIEW_SORT`; pin previous/next walk files in that order
//! (`src/ui/preview_window/pin_navigation.rs::order`) — a listing walked in another order is a
//! listing the pin walks wrongly.

use super::*;

/// TTL of `EXPLORER_WINDOW_CACHE` entries ("is this HWND a previewable listing?").
/// UNIT: milliseconds; `focus_items::is_explorer_window` accepts entries `<=` this age.
pub(super) const EXPLORER_WINDOW_CACHE_TTL_MS: u64 = 1000;
/// Cap on `EXPLORER_LAST_REAL_FOLDERS` entries; when full, one arbitrary key is evicted
/// (`locations::cache_explorer_real_folder`).
pub(super) const EXPLORER_REAL_FOLDER_CACHE_MAX_ENTRIES: usize = 256;
/// Folder/location probe cadence while a preview is active, and after navigation input.
/// UNIT: milliseconds (`input::folder_probe_interval_ms`, `main_loop::run_explorer_hook`).
pub(super) const FOLDER_PROBE_MS: u64 = 200;
/// Folder/location probe cadence while no preview is active.
/// UNIT: milliseconds.
pub(super) const IDLE_FOLDER_PROBE_MS: u64 = 750;
/// Window after a navigation trigger in which the folder probe stays at `FOLDER_PROBE_MS`.
/// UNIT: milliseconds.
pub(super) const FOLDER_PROBE_TRIGGER_MS: u64 = 400;
/// Post-change probe backoff: `main_loop::run_explorer_hook` resets the hook immediately on a
/// changed display signature (display set, per-display DPI, primary flag; see
/// `probe_trace::current_display_signature`) and passes this as
/// `HookSession::reset_for_env_change`'s `backoff_ms` (`explorer_probe_backoff_until`). The tray
/// wndproc marks the layout dirty on `WM_DISPLAYCHANGE`, `WM_DPICHANGED`, and `SPI_SETWORKAREA`
/// `WM_SETTINGCHANGE` (`src/shell/tray/event_loop.rs`), so the hook never polls for it.
/// UNIT: milliseconds.
pub(super) const DISPLAY_CHANGE_BACKOFF_MS: u64 = 1500;
/// How long after keyboard navigation input keyboard-focus probing stays armed and a focus move
/// counts as key-driven. UNIT: milliseconds (`probe_trace::should_probe_keyboard_focus`,
/// `pin_watch::PinUpdateWatch::focus_moved_by_key`).
pub(super) const KEYBOARD_FOCUS_INPUT_GRACE_MS: u64 = 500;
/// How long after any user input the hover resolver still probes and idle backoff stays off.
/// UNIT: milliseconds (`probe_trace::should_probe_hover_resolver`,
/// `main_loop::hook_is_idle_for_backoff`).
pub(super) const HOVER_RESOLVER_INPUT_GRACE_MS: u64 = 1500;
/// How long an unresolved click is held for retry before release; held in
/// `PinUpdateWatch::pending`.
///
/// WHY: the click press ticket can be read on one tick only, and Explorer/UI Automation may not
/// yet answer the listing under the hand (the click took focus from the pin, or gave it back to
/// Explorer). The hold is retried until it resolves, the pointer moves past the threshold, the
/// listing under the point changes, or `now - at > PIN_CLICK_RETRY_MS` (strict).
/// UNIT: milliseconds; same 500 ms window as `KEYBOARD_FOCUS_INPUT_GRACE_MS`.
pub(super) const PIN_CLICK_RETRY_MS: u64 = 500;
/// Minimum interval between UI Automation keyboard-focus probes while a key is pressed or a pin
/// follows the keyboard. UNIT: milliseconds; the focus read is a crossing into Explorer, so it is
/// throttled rather than polled every tick (`pin_watch::PinUpdateWatch::follow`).
pub(super) const KEYBOARD_FOCUS_PROBE_MS: u64 = 30;

/// Hover-loop sleep (`explorer_pace(state, tick_ms).0`) and state-recheck interval
/// (`explorer_pace(state, tick_ms).1`) per `ExplorerState`
/// (`src/shell/explorer_hook/window_state.rs::explorer_pace`).
///
/// UNIT: milliseconds. The active state's sleep is the `tick_ms` setting rather than a constant
/// (it trades move response against CPU cost); its recheck is `STATE_RECHECK_ACTIVE_MS`.
pub(super) const DEEP_SLEEP_MS: u64 = 1000; // NoExplorerWindows
pub(super) const LONG_SLEEP_MS: u64 = 500; // AllMinimized / HiddenByForeground
pub(super) const MEDIUM_SLEEP_MS: u64 = 150; // VisibleNotFocused
pub(super) const STATE_RECHECK_DEEP_MS: u64 = 2000; // NoExplorerWindows
pub(super) const STATE_RECHECK_LONG_MS: u64 = 1000; // AllMinimized / HiddenByForeground
pub(super) const STATE_RECHECK_MEDIUM_MS: u64 = 300; // VisibleNotFocused
pub(super) const STATE_RECHECK_ACTIVE_MS: u64 = 100; // ActiveFocus

/// How long the preview loop may go without ticking before the hook ends the engines it holds.
///
/// WHY: idle-tier engines are the preview loop's to end; a stalled loop cannot end them, leaving
/// orphaned processes. `main_loop::run_explorer_hook` calls
/// `probe_trace::end_engines_of_a_stalled_preview` once per stall when
/// `crate::app::seam::preview_stall_ms() >= PREVIEW_STALL_MS`; that skips a showing WebView2
/// document and otherwise calls `engine_processes::terminate_all_owned`. Stall age is the time
/// since the preview loop's last tick (`seam::preview_stall_ms`); its waits top out at 1500 ms
/// idle (`FRAME_WAIT_MS` is 16 ms with frames moving; static previews 150/50 ms — see
/// `src/ui/preview_window/tick.rs`), so 3000 ms of quiet is stuck work or a dead loop, not a
/// wait.
/// UNIT: milliseconds.
pub(super) const PREVIEW_STALL_MS: u64 = 3000;
/// Base pointer-movement threshold before the pointer counts as moved at all.
/// UNIT: logical pixels, scaled by `dpi / 96.0` and rounded
/// (`resolver::KeyboardPointerPause::move_threshold_px`).
pub(super) const MOUSE_MOVE_PIXELS: f32 = 5.0;
/// Wider pointer-movement threshold while the keyboard owns the screen or the pointer is frozen,
/// so a nudge cannot cancel a keyboard preview. UNIT: logical px (same scaling as
/// `MOUSE_MOVE_PIXELS`).
pub(crate) const KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS: f32 = 20.0;
/// Deadline for `KeyboardPointerPause` to observe a stable preview box after a keyboard preview
/// spawn; while pending, the pointer is frozen
/// (`resolver::KeyboardPointerPause::watch_for_box`).
/// UNIT: milliseconds.
pub(super) const KEYBOARD_PREVIEW_BOX_WATCH_MS: u64 = 2500;
pub(super) const VK_BACK_CODE: i32 = 0x08;
pub(super) const VK_CONTROL_CODE: i32 = 0x11;
pub(super) const VK_MENU_CODE: i32 = 0x12;
pub(super) const VK_T_CODE: i32 = 0x54;
pub(super) const VK_LWIN_CODE: i32 = 0x5B;
pub(super) const VK_RWIN_CODE: i32 = 0x5C;
/// Parent-climb bound for the UIA element walks: `ui_elements::walk_to_item` checks the start
/// element plus at most this many ancestors, and `ui_elements::view_bounds` skips at most this
/// many consecutive `UIA_GroupControlTypeId` ancestors above the item's parent. Rows sit a few
/// levels under the point's leaf (icon, label, row text); the bound stops a misbehaving provider
/// from costing an unbounded walk.
pub(super) const POINTER_ITEM_ANCESTOR_LIMIT: usize = 8;
/// Cap on `IShellWindows` registrations walked per view probe
/// (`shell_views::folder_views_for_window` iterates `0..count.min(SHELL_WINDOW_LIMIT)`); a
/// larger collection still walks only that prefix rather than all of it on every probe.
pub(super) const SHELL_WINDOW_LIMIT: i32 = 64;

/// HWND (`isize`) -> last usable real folder path; populated by
/// `locations::cache_explorer_real_folder`, cleared by
/// `probe_trace::clear_shell_view_probe_caches`, capped by `EXPLORER_REAL_FOLDER_CACHE_MAX_ENTRIES`.
pub(super) static EXPLORER_LAST_REAL_FOLDERS: Lazy<Mutex<HashMap<isize, String>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));
/// HWND (`isize`) -> (is previewable listing, read time); TTL `EXPLORER_WINDOW_CACHE_TTL_MS`,
/// read/written by `focus_items::is_explorer_window`, cleared by `clear_shell_view_probe_caches`.
pub(super) static EXPLORER_WINDOW_CACHE: Lazy<Mutex<HashMap<isize, (bool, Instant)>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Folder path -> sort last read from the view drawing it (`ViewSort`).
///
/// WHY cached rather than asked on click: a click on a column header is the one moment nothing is
/// hovered; the sort is whatever was read while an item of that folder was last hovered
/// (`note_view_sort` runs per anchored item read in `shell_views::item_file_path`). A header
/// click drops the item memo (`ItemResolver::forget_item`, `main_loop.rs`), so the next item read
/// refreshes the entry.
///
/// Keyed by folder, not window: two windows on one folder share one listing order, and one window
/// with several tabs is several folders. A folder never hovered has no entry;
/// `src/ui/preview_window/pin_navigation.rs::order` then falls back to natural name order.
pub(super) static VIEW_SORT: Lazy<Mutex<HashMap<PathBuf, ViewSort>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// A view's sort for a folder: the column key and its direction, passed from `view_sort_of` to
/// `pin_navigation::order`; `None` means natural name order.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) struct ViewSort {
    pub(crate) key: SortKey,
    pub(crate) descending: bool,
}

/// The four columns whose order pin previous/next can reproduce
/// (`src/ui/preview_window/pin_navigation.rs::order`): `Name` (natural compare), `DateModified`,
/// `Size`, and `FileType` (kind rank + name tie-break).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum SortKey {
    Name,
    DateModified,
    Size,
    FileType,
}

/// The `ViewSort` last remembered for `folder`, or `None` if none was seen or the lock is
/// poisoned. `None` makes `pin_navigation::order` fall back to natural name order rather than
/// guess a column.
pub(crate) fn view_sort_of(folder: &Path) -> Option<ViewSort> {
    VIEW_SORT.lock().ok()?.get(folder).copied()
}

/// Maximum entries in `VIEW_SORT`; `remember_view_sort` evicts one arbitrary entry when full, so
/// sweeping the pointer across a drive cannot grow the map without bound.
pub(super) const VIEW_SORT_LIMIT: usize = 256;

/// Store `sort` for `folder` in `VIEW_SORT` (no-op if the lock is poisoned): removes any existing
/// entry for `folder`, drops one arbitrary key (`HashMap` iteration order) when `VIEW_SORT_LIMIT`
/// would be exceeded, then inserts.
pub(super) fn remember_view_sort(folder: PathBuf, sort: ViewSort) {
    let Ok(mut sorts) = VIEW_SORT.lock() else {
        return;
    };

    // Replacing an existing folder is done with retain-then-insert, so a header click cannot grow
    // the map with a duplicate key. Eviction takes whatever `HashMap::keys().next` yields:
    // re-reading a sort costs a few Shell crossings, so no recency order is kept beside it.
    sorts.retain(|held, _| *held != folder);
    if sorts.len() >= VIEW_SORT_LIMIT {
        if let Some(dropped) = sorts.keys().next().cloned() {
            sorts.remove(&dropped);
        }
    }
    sorts.insert(folder, sort);
}

/// Ask `view` for its sort: `GetSortColumnCount`, `GetCurrentFolderFlags`, and the first
/// `SORTCOLUMN` from `GetSortColumns` (a one-element buffer); passes all three to
/// `sort_from_columns`. Any failed call answers `None`, a normal "nothing reproducible" answer
/// rather than an error.
pub(super) fn read_view_sort(view: &IFolderView2) -> Option<ViewSort> {
    unsafe {
        let count = view.GetSortColumnCount().ok()?;
        let flags = view.GetCurrentFolderFlags().ok()?;

        let mut columns = [SORTCOLUMN::default()];
        let column = view
            .GetSortColumns(&mut columns)
            .ok()
            .map(|()| (columns[0].propkey, columns[0].direction));

        sort_from_columns(count, flags, column)
    }
}

/// Whether a view's answers name a reproducible sort and, if so, which one.
/// CONTRACT:
/// - `count <= 0` -> `None`: icon/tile/list/medium-icon views report no sort columns (normal
///   answer; the pin walk falls back to name order).
/// - `flags & FWF_AUTOARRANGE == 0` -> `None`: auto-arrange off means items sit where the user
///   dropped them, a drag order that is not a column this app can reproduce.
/// - `column == None` or `sort_key_of(&propkey) == None` -> `None`; otherwise
///   `descending = direction == SORT_DESCENDING`.
pub(super) fn sort_from_columns(
    count: i32,
    flags: u32,
    column: Option<(PROPERTYKEY, SORTDIRECTION)>,
) -> Option<ViewSort> {
    if count <= 0 {
        return None;
    }

    if flags & FWF_AUTOARRANGE.0 as u32 == 0 {
        return None;
    }

    let (key, direction) = column?;

    Some(ViewSort {
        key: sort_key_of(&key)?,
        descending: direction == SORT_DESCENDING,
    })
}

/// The four column keys `sort_key_of` matches, written out instead of imported: the `windows`
/// crate binds `PKEY_*` storage keys only under the `Win32_Storage_EnhancedStorage` feature,
/// which this app does not enable (`Cargo.toml`).
///
/// CONTRACT: compared whole (GUID + PID), never by a locale-printed column name, so an
/// unsupported column is rejected in every language.
///
/// GOTCHA: all four match Windows' own `PKEY_*` definitions in `FMTID_Storage`
/// (`{B725F130-47EF-101A-A5F1-02608C9EEBAC}`): `PKEY_ItemNameDisplay` (pid 10), `PKEY_Size`
/// (pid 12), `PKEY_DateModified` (pid 14), and `PKEY_ItemTypeText` (pid 4 — Explorer's `Type`
/// sort column, `System.ItemTypeText`). Keep `PKEY_FILE_TYPE` on pid 4: pid 26 is not a defined
/// Windows property key and left a `Type`-sorted listing unmapped to `SortKey::FileType`.
pub(super) const PKEY_ITEM_NAME_DISPLAY: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
    pid: 10,
};
pub(super) const PKEY_SIZE: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
    pid: 12,
};
pub(super) const PKEY_DATE_MODIFIED: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
    pid: 14,
};
pub(super) const PKEY_FILE_TYPE: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
    pid: 4,
};

/// Map a property key to the `SortKey` this app can reproduce, or `None` for any other column
/// (e.g. tags or `Date created`): an unsupported column falls back to name order rather than a
/// half-right order.
pub(super) fn sort_key_of(key: &PROPERTYKEY) -> Option<SortKey> {
    if *key == PKEY_ITEM_NAME_DISPLAY {
        Some(SortKey::Name)
    } else if *key == PKEY_DATE_MODIFIED {
        Some(SortKey::DateModified)
    } else if *key == PKEY_SIZE {
        Some(SortKey::Size)
    } else if *key == PKEY_FILE_TYPE {
        Some(SortKey::FileType)
    } else {
        None
    }
}

/// Record `view`'s folder sort, or drop what was remembered for it.
/// CONTRACT:
/// - `view_folder_path` returns `None` (`search-ms:` view): nothing is remembered or removed.
/// - folder known and `read_view_sort` returns `Some(sort)`: `remember_view_sort`.
/// - folder known and `read_view_sort` returns `None` (no columns, auto-arrange off, unknown
///   key): remove the folder's entry so a stale sort does not stand for a changed listing.
pub(super) fn note_view_sort(view: &AnsweredView) {
    let folder = view_folder_path(view);

    match (read_view_sort(&view.folder_view), folder.clone()) {
        (Some(sort), Some(folder)) => remember_view_sort(folder, sort),
        (_, Some(folder)) => {
            if let Ok(mut sorts) = VIEW_SORT.lock() {
                sorts.remove(&folder);
            }
        }
        _ => {}
    }
}

/// The folder path `view` shows, for `VIEW_SORT`: `None` for a `search-ms:` location
/// (`locations::is_search_ms_url`), or when `LocationURL` or
/// `locations::get_shell_view_folder_path(&view.shell_view)` fails.
pub(super) fn view_folder_path(view: &AnsweredView) -> Option<PathBuf> {
    unsafe {
        let url = view.browser.LocationURL().ok()?.to_string();
        if is_search_ms_url(&url) {
            return None;
        }

        get_shell_view_folder_path(&view.shell_view).map(PathBuf::from)
    }
}

/// Monotonic count of Explorer restarts seen, bumped by the tray thread when the `TaskbarCreated`
/// broadcast arrives (`src/shell/tray/event_loop.rs`). WHY a count, not a flag: the hook loop is
/// the thread that must notice the restart and rebuild its Shell objects, and a reset flag could
/// be set and cleared between two of its ticks; a count cannot miss an event.
pub(super) static EXPLORER_RESTARTS: AtomicU64 = AtomicU64::new(0);

/// Retry interval for building `IShellWindows` after a failed attempt; building fails while the
/// shell is coming up (logon, just after restart), and a missing collection answers like a dead
/// one. UNIT: milliseconds; `main_loop::run_explorer_hook` rebuilds when `shell_windows.is_none()`
/// and this elapsed (`ItemResolver::rebuild_shell`).
pub(super) const SHELL_COLLECTION_RETRY_MS: u64 = 1000;

/// Probe backoff after an Explorer restart: the hook resets immediately
/// (`HookSession::reset_for_env_change` with `clear_focus_baseline = true`) and holds off probing
/// while the new shell is still putting up its windows. UNIT: milliseconds; `main_loop.rs`.
pub(super) const EXPLORER_RESTART_BACKOFF_MS: u64 = 1500;

/// Bump `EXPLORER_RESTARTS`. Called from the tray window procedure on the `TaskbarCreated`
/// broadcast (Explorer restarted): every Shell object this app holds is an explorer.exe proxy
/// into the dead process, so the hook rebuilds them on the count change.
pub fn note_explorer_restart() {
    EXPLORER_RESTARTS.fetch_add(1, Ordering::SeqCst);
}

/// Current `EXPLORER_RESTARTS` count; only `note_explorer_restart` (tray thread) writes it, and
/// the hook loop reads it each tick (`main_loop::run_explorer_hook`).
pub(super) fn explorer_restart_count() -> u64 {
    EXPLORER_RESTARTS.load(Ordering::SeqCst)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `PKEY_FILE_TYPE` is `PKEY_ItemTypeText` (`System.ItemTypeText`, the property key Explorer's
    /// `Type` sort column sorts on): `FMTID_Storage` pid 4. Pid 26 is not a defined Windows
    /// property key, so a listing sorted by `Type` never mapped to `SortKey::FileType`.
    #[test]
    fn the_file_type_column_is_the_item_type_text_property() {
        assert_eq!(
            PKEY_FILE_TYPE.pid, 4,
            "Explorer's Type column is FMTID_Storage pid 4 (PKEY_ItemTypeText)"
        );
        assert_eq!(sort_key_of(&PKEY_FILE_TYPE), Some(SortKey::FileType));
        assert_eq!(
            sort_key_of(&PROPERTYKEY {
                fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
                pid: 26,
            }),
            None,
            "the old pid 26 is not a FileType column"
        );
    }
}
