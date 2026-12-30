//! Desktop icon list: the `SysListView32` (`FolderView`) under the desktop's `SHELLDLL_DefView`,
//! itself under `Progman` or a `WorkerW` (animated wallpaper).
//!
//! It is a listing like a folder view with one key difference: the desktop is not enumerated by
//! `IShellWindows`, so the normal folder-window view walk has nothing to match. Its Shell view is
//! obtained by desktop identity instead: `IShellWindows::FindWindowSW` with `CSIDL_DESKTOP` /
//! `SWC_DESKTOP` / `SWFO_NEEDDISPATCH`, then the same `IServiceProvider` -> `IShellBrowser` ->
//! `IShellView` -> `IFolderView2` walk. Rows are read through `list_view` (`row_at_in_list` /
//! `focused_row_in_list`), giving box/name/index without a UI Automation walk.
//!
//! UNIT: `HoveredItem::index` is one-based (`ListViewRow::item` adds 1); `IFolderView2::GetItem`
//! takes zero-based positions, so `item_path` subtracts 1.
//!
//! GOTCHA: the desktop `IFolderView2` item order is assumed to match the icon list's row order, but
//! `src/shell/explorer_hook/shell_views.rs::view_item` verifies the display name at that position;
//! on `NotHeld`, `find_item_by_name` does a bounded by-name walk (`0..BY_NAME_LIMIT`).
//!
//! CONTRACT: the desktop is one place whatever icon is hovered: `anchored_view_context` returns
//! `window.frame` as `shell_view_hwnd` with no folder/URL for `Listing::Desktop`.

use super::*;
use windows::core::PCWSTR;
use windows::Win32::UI::WindowsAndMessaging::FindWindowExW;

/// Desktop frame (`Progman` or `WorkerW` holding `SHELLDLL_DefView` -> `SysListView32`) that
/// `window` belongs to, or `None` when `window` is not part of that tree.
///
/// Uses `src/shell/window_classes.rs::desktop_class_matches` (tree-only, no visibility check);
/// `app::seam::a_listing_is_previewed` answers the stricter `desktop_listing_matches` (frame and
/// icon list both visible).
pub(super) fn the_desktop_frame_of(window: HWND) -> Option<isize> {
    crate::shell::window_classes::desktop_class_matches(window)
        .then(|| crate::shell::window_classes::the_frame_of(window).0 as isize)
}

/// Desktop's icon `SysListView32` under `frame`, only while the list window is visible.
///
/// A hidden list (`View → Show desktop icons` off) still exists and hit-tests at the screen point;
/// resolving its rows would preview an icon the user cannot see.
fn the_desktop_list(frame: HWND) -> Option<HWND> {
    if frame.is_invalid() {
        return None;
    }

    // Safety: two read-only `FindWindowExW` lookups by class under the desktop's own frame; handles
    // are owned by the desktop and not dereferenced.
    unsafe {
        let def_view = FindWindowExW(frame, None, w!("SHELLDLL_DefView"), PCWSTR::null()).ok()?;
        if def_view.is_invalid() {
            return None;
        }
        let list = FindWindowExW(def_view, None, w!("SysListView32"), PCWSTR::null()).ok()?;
        (!list.is_invalid() && IsWindowVisible(list).as_bool()).then_some(list)
    }
}

/// Desktop row at screen `point`, or `None` when `point` is over no icon (hidden list included).
pub(super) fn row_at(
    resolver: &mut ItemResolver,
    frame: isize,
    point: POINT,
) -> Option<ListViewRow> {
    let list = the_desktop_list(HWND(frame as *mut core::ffi::c_void))?;
    row_at_in_list(resolver, list, point)
}

/// Desktop row the keyboard is on: focused icon, else first selected icon, else `None`.
pub(super) fn focused_row(resolver: &mut ItemResolver, frame: isize) -> Option<ListViewRow> {
    let list = the_desktop_list(HWND(frame as *mut core::ffi::c_void))?;
    focused_row_in_list(resolver, list)
}

/// Desktop's Shell view as the single-element `AnsweredView` list for `frame`; empty on any failure
/// (no `resolver.shell_windows`, `FindWindowSW`/COM query failure, or the view window's
/// `the_frame_of != frame`, so a `WorkerW` holding only wallpaper cannot borrow the desktop's view).
///
/// ORDER: `FindWindowSW(CSIDL_DESKTOP, SWC_DESKTOP, SWFO_NEEDDISPATCH)` returns the browser
/// `IDispatch`; `IWebBrowser2` + `IServiceProvider::QueryService(SID_STopLevelBrowser)` ->
/// `IShellBrowser::QueryActiveShellView` -> `IShellView` cast to `IFolderView2`, plus
/// `IShellView -> IUnknown` raw identity for `AnsweredView::view_identity`.
/// Probes `PROBE_VIEW_WALKS` and `PROBE_VIEW_WINDOWS` like the folder-window walk.
pub(super) fn views_for_desktop(resolver: &ItemResolver, frame: isize) -> Vec<AnsweredView> {
    let Some(shell_windows) = resolver.shell_windows.as_ref() else {
        return Vec::new();
    };
    note_probe(&PROBE_VIEW_WALKS);

    let mut desktop_hwnd = 0i32;
    let location = VARIANT::from(CSIDL_DESKTOP as i32);
    let root = VARIANT::default();
    let Ok(dispatch) = (unsafe {
        shell_windows.FindWindowSW(
            &location,
            &root,
            SWC_DESKTOP,
            &mut desktop_hwnd,
            SWFO_NEEDDISPATCH,
        )
    }) else {
        return Vec::new();
    };
    note_probe(&PROBE_VIEW_WINDOWS);

    let Ok(browser) = dispatch.cast::<IWebBrowser2>() else {
        return Vec::new();
    };
    let Ok(provider) = dispatch.cast::<IServiceProvider>() else {
        return Vec::new();
    };
    let Ok(shell_browser) =
        (unsafe { provider.QueryService::<IShellBrowser>(&SID_STopLevelBrowser) })
    else {
        return Vec::new();
    };
    let Ok(shell_view) = (unsafe { shell_browser.QueryActiveShellView() }) else {
        return Vec::new();
    };
    let view_hwnd = unsafe { shell_view.GetWindow() }
        .map(|hwnd| hwnd.0 as isize)
        .unwrap_or_default();
    if view_hwnd == 0
        || crate::shell::window_classes::the_frame_of(HWND(view_hwnd as *mut core::ffi::c_void)).0
            as isize
            != frame
    {
        return Vec::new();
    }
    let Ok(folder_view) = shell_view.cast::<IFolderView2>() else {
        return Vec::new();
    };
    let Ok(identity) = shell_view.cast::<IUnknown>() else {
        return Vec::new();
    };

    vec![AnsweredView {
        view_identity: Interface::as_raw(&identity),
        view_hwnd,
        browser,
        shell_view,
        folder_view,
    }]
}

/// File a desktop icon stands for, read from the desktop Shell view at the row's position.
///
/// UNIT: `item.index` is one-based; `GetItem` takes `index - 1` (missing index answers `None`).
/// CONTRACT: views come from `frame_views(resolver, window.frame, shell_window_count(resolver))`;
/// `window.view_holding(views)` picks the view containing `item.drawn_in`, else the sole view when
/// `views.len() == 1`; no view answers `None`. `view_item(&view.folder_view, index, &item.name)`:
/// `File(path) -> Some(path)`, `NoFile | Unaskable -> None`, `NotHeld -> find_item_by_name(...)`
/// (bounded by-name fallback when view/list order disagrees). Folders, virtual items, and non-media
/// or cloud-placeholder paths normalize to `None` inside `view_item` / `normalize_media_path`.
/// Trace: `note_pin_click!` line `desktop item <name> -> <path|->`.
pub(super) fn item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    let index = item.index? - 1;
    let registrations = shell_window_count(resolver);
    let answer = {
        let views = frame_views(resolver, window.frame, registrations);
        let view = window
            .view_holding(views)
            .or_else(|| (views.len() == 1).then_some(0))
            .and_then(|position| views.get(position));
        let view = view?;

        match view_item(&view.folder_view, index, &item.name) {
            ViewItem::File(path) => Some(path),
            ViewItem::NoFile | ViewItem::Unaskable => None,
            ViewItem::NotHeld => find_item_by_name(&view.folder_view, &item.name),
        }
    };

    note_pin_click!(
        "desktop item  {}  -> {}",
        item.name,
        answer
            .as_deref()
            .map_or_else(|| "-".to_string(), |path| path.display().to_string()),
    );

    answer
}

/// Bound on zero-based item positions `find_item_by_name` probes (`0..4096`): far above any ordinary
/// desktop icon count, and terminates a walk even if the view keeps answering `GetItem`; the loop
/// also stops at the first failing `GetItem`.
const BY_NAME_LIMIT: i32 = 4096;

/// First desktop item (zero-based position < `BY_NAME_LIMIT`) whose display name matches
/// `expected_name` (`item_display_name_matches`: trimmed, case-insensitive `SIGDN_NORMALDISPLAY`),
/// returning its normalized filesystem path (`shell_item_filesystem_path` + `normalize_media_path`).
/// Used only when `view_item` reports `NotHeld` (view/list order disagreement).
fn find_item_by_name(folder_view: &IFolderView2, expected_name: &str) -> Option<PathBuf> {
    for index in 0..BY_NAME_LIMIT {
        let Ok(item) = (unsafe { folder_view.GetItem::<IShellItem>(index) }) else {
            break;
        };
        if !item_display_name_matches(&item, expected_name) {
            continue;
        }
        return shell_item_filesystem_path(&item).and_then(normalize_media_path);
    }

    None
}
