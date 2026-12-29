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
    // Safety: the default procedure answers a message this test window's class never handles.
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// A window of this test's own, named after a class the Shell uses: class names are per process, so a
/// name Explorer holds is free here and the tree is the part of the desktop the test is about. The
/// window is made where no display is and is never shown.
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

/// **The desktop's icon view is classified as its own listing**, out of the same tree the Shell draws
/// it in: `Progman` -> `SHELLDLL_DefView` -> `SysListView32`. The window under the pointer is the list
/// (or the view), the frame is `Progman`, and both name the listing the desktop answers by — so the
/// pointer's item walk, the keyboard's, and the Shell view lookup all branch the same way.
#[test]
fn a_desktop_icon_view_resolves_as_the_desktop_listing() {
    // Safety: every window here is this test's own, made where no display is, and put away below.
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

    // Safety: every handle is this test's own and each is put away once here.
    unsafe {
        let _ = DestroyWindow(desktop);
        let _ = DestroyWindow(def_view);
        let _ = DestroyWindow(list);
    }
}
