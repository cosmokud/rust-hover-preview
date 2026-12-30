use super::*;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::LRESULT;
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, WINDOW_EX_STYLE, WNDCLASSW,
    WS_CHILD, WS_POPUP,
};

unsafe extern "system" fn a_window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: windows::Win32::Foundation::WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // SAFETY: `DefWindowProcW` answers a message this test window's class never handles.
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// Test-owned window registered under a Shell class name (`Progman`, `SHELLDLL_DefView`,
/// `SysListView32`); class names are per process, so names Explorer holds are free here.
/// SAFETY: caller owns the returned HWND (children are destroyed with their parent) and must
/// `DestroyWindow` it; created off-screen at `(-32000, -32000)` 320x240 and never shown;
/// `WS_CHILD` when `parent` is `Some`, else `WS_POPUP` top-level.
unsafe fn a_window(class: PCWSTR, parent: Option<HWND>) -> HWND {
    let instance = unsafe { GetModuleHandleW(None) }.expect("this module");
    let wc = WNDCLASSW {
        lpfnWndProc: Some(a_window_proc),
        hInstance: instance.into(),
        lpszClassName: class,
        ..Default::default()
    };
    let _ = unsafe { RegisterClassW(&wc) };
    let style = if parent.is_some() { WS_CHILD } else { WS_POPUP };
    unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            class,
            w!(""),
            style,
            -32000,
            -32000,
            320,
            240,
            parent.unwrap_or_default(),
            None,
            None,
            None,
        )
    }
    .expect("a window of the test's own")
}

/// Desktop icon view classifies as `Listing::Desktop` out of the Shell's own tree
/// `Progman` -> `SHELLDLL_DefView` -> `SysListView32` (`desktop::the_desktop_frame_of`,
/// `shell_views::item_window_of`).
/// Both the view and the list under `Progman` resolve to the same frame, and `Listing::of`
/// classifies both as `Desktop`, so pointer walk, keyboard walk and Shell view lookup branch the
/// same way.
/// INVARIANT: the never-shown icon list is still `Listing::Desktop` but NOT
/// `window_classes::desktop_listing_matches` (that requires the visible icon list), so a hidden
/// icon view is no listing a preview is made in.
#[test]
fn a_desktop_icon_view_resolves_as_the_desktop_listing() {
    // SAFETY: every window is this test's own, created off-screen; handles are destroyed below.
    let (desktop, def_view, list) = unsafe {
        let desktop = a_window(w!("Progman"), None);
        let def_view = a_window(w!("SHELLDLL_DefView"), Some(desktop));
        let list = a_window(w!("SysListView32"), Some(def_view));
        (desktop, def_view, list)
    };

    assert_eq!(
        crate::shell::explorer_hook::desktop::the_desktop_frame_of(list),
        Some(desktop.0 as isize),
        "the icon list's desktop frame is Progman"
    );
    assert_eq!(
        crate::shell::explorer_hook::desktop::the_desktop_frame_of(def_view),
        Some(desktop.0 as isize),
        "and the view it is drawn in holds the same frame"
    );
    let window = item_window_of(list).expect("the desktop list is a window an item can be read in");
    assert_eq!(window.frame, desktop.0 as isize);
    assert_eq!(window.drawn_in, list.0 as isize);
    assert!(
        window.is(Listing::Desktop),
        "the desktop is its own listing, not an Explorer folder window"
    );
    assert!(
        !crate::shell::window_classes::desktop_listing_matches(list),
        "and a hidden icon view — the window this test made, never shown — is not a listing a preview \
         is made in"
    );

    // SAFETY: every handle is this test's own; each is passed to `DestroyWindow` once (children
    // cascade from `desktop`), errors ignored.
    unsafe {
        let _ = DestroyWindow(desktop);
        let _ = DestroyWindow(def_view);
        let _ = DestroyWindow(list);
    }
}
