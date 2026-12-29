//! **The desktop's icon list**: the `SysListView32` (`FolderView`) inside the desktop's
//! `SHELLDLL_DefView` under `Progman` (or the `WorkerW` an animated wallpaper uses).
//!
//! It is a listing like a folder view, with one difference that decides every road here: the desktop
//! is not in the `IShellWindows` collection, so the walk that finds a folder window's views has
//! nothing to match. Its Shell view is asked for by the desktop's own identity instead
//! (`IShellWindows::FindWindowSW` with `CSIDL_DESKTOP`/`SWC_DESKTOP`), and that view's `IFolderView2`
//! orders its items exactly as the list view does — so the row index the list's own `LVM_HITTEST`
//! answers with is the position `GetItem` takes, and the file is the `IShellItem`'s filesystem path.
//!
//! The rows are read out of the list's own process through `list_view`, like Everything's results and
//! a Q-Dir pane. That is what gives the item's box and name without walking UI Automation's tree, and
//! the index is the one fact `IFolderView2` needs to name the file.
//!
//! **The desktop is one place**, whatever icon the pointer is over: its frame is the view's identity
//! for the folder-change gate (see `anchored_view_context`).

use super::*;
use windows::core::PCWSTR;
use windows::Win32::UI::WindowsAndMessaging::FindWindowExW;

/// The desktop frame a window stands in, where the window is part of the desktop's own icon view.
///
/// The frame is `Progman`, or the `WorkerW` an animated wallpaper moves the icon view under. It is
/// asked of `window_classes::desktop_class_matches`, which is the same test `a_listing_is_previewed`
/// answers for the desktop.
pub(super) fn the_desktop_frame_of(window: HWND) -> Option<isize> {
    crate::shell::window_classes::desktop_class_matches(window)
        .then(|| crate::shell::window_classes::the_frame_of(window).0 as isize)
}

/// The desktop's `SysListView32` under `frame`, where the icon view is showing.
///
/// A hidden list (`View → Show desktop icons` off) is no list to read a row from: its items still
/// exist and still answer a hit test at the screen point, and a preview of an icon the user cannot
/// see is worse than none.
fn the_desktop_list(frame: HWND) -> Option<HWND> {
    if frame.is_invalid() {
        return None;
    }

    // Safety: two lookups of a window the desktop already holds, by class and nothing else.
    unsafe {
        let def_view = FindWindowExW(frame, None, w!("SHELLDLL_DefView"), PCWSTR::null()).ok()?;
        if def_view.is_invalid() {
            return None;
        }
        let list = FindWindowExW(def_view, None, w!("SysListView32"), PCWSTR::null()).ok()?;
        (!list.is_invalid() && IsWindowVisible(list).as_bool()).then_some(list)
    }
}

/// The desktop row a point on the screen is on, or nothing where the point is over no icon.
pub(super) fn row_at(
    resolver: &mut ItemResolver,
    frame: isize,
    point: POINT,
) -> Option<ListViewRow> {
    let list = the_desktop_list(HWND(frame as *mut core::ffi::c_void))?;
    row_at_in_list(resolver, list, point)
}

/// The desktop row the keyboard is on, or nothing where no icon is focused or selected.
pub(super) fn focused_row(resolver: &mut ItemResolver, frame: isize) -> Option<ListViewRow> {
    let list = the_desktop_list(HWND(frame as *mut core::ffi::c_void))?;
    focused_row_in_list(resolver, list)
}

/// The desktop's own Shell view, as the one `AnsweredView` the window's views are made of.
///
/// The desktop is not registered in `IShellWindows`' enumeration, so it is found by the special
/// `FindWindowSW` ask: `CSIDL_DESKTOP` with `SWC_DESKTOP` returns the desktop's browser dispatch, and
/// the same `IServiceProvider`/`IShellBrowser` walk a folder window's view takes gives its
/// `IShellView` and `IFolderView2`. The view is accepted only when its window belongs to `frame`, so a
/// `WorkerW` wallpaper window that holds no icon view cannot borrow the desktop's.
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

/// The file a desktop icon stands for, read from the desktop Shell view at the row's own position.
///
/// The row index is the list's — one-based in `HoveredItem`, zero-based in `IFolderView2` — and the
/// item the view holds there is checked against the name the list draws, the same identity check a
/// folder view answers (see `view_item`). An order the view and the list disagree on falls back to a
/// bounded walk of the view's items by display name, so a desktop whose list was rearranged between
/// the two reads still names the icon under the pointer; a folder, a virtual item or a kind nothing
/// previews answers nothing.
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

/// How many desktop items the by-name fallback will look through: far more than the desktop of any
/// ordinary session holds, and a bound so a view that answers an unexpected count is still a walk
/// that ends.
const BY_NAME_LIMIT: i32 = 4096;

/// The desktop item whose display name matches `expected_name`, for the rare case the view's order
/// and the list's row index disagree.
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
