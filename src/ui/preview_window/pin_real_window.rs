//! The pin's own window: a window of this app's that Windows treats as a window, for a pin that is
//! to be one.
//!
//! **Why it is a second window rather than the preview's.** The window a hover is drawn in is
//! created as a non-activating tool window, and that is not a defect to be fixed later: a hover
//! appears under a pointer that may be in the middle of renaming a file, and a window that took the
//! focus would swallow the name being typed. The pin is the opposite case — the hand pressed it, the
//! user is in it, and it is meant to be raised, listed, minimized and restored the way every other
//! window is. What Windows decides from the styles of a window (does it hold a taskbar button, is it
//! in Alt+Tab, may a click activate it) is asked of a window once, when it is made, so the two uses
//! cannot share one window: a pin made out of the hover's window is a pin that Windows will never
//! raise on a click, which is the whole reason this app once had to raise it with the topmost band
//! and take that band off again.
//!
//! So a pin that is to be a window gets this one: not a tool window, not non-activating, layered
//! because its edges are alpha, and no band in its styles at all — the setting asks for the band when
//! the pin is shown, and asks for the ordinary band when it is not (see `pin_lifecycle::band_place`
//! for the band the setting names).
//!
//! What is *not* here is as much the point: no message of its own for presses, because Windows
//! activates the window a press lands on and a press on this window is a press on the pin; no
//! stand-in in the taskbar, because this window brings its own button; no mirror, because the Shell
//! draws a thumbnail of the window itself while it is up. A pin that is a window needs none of that,
//! and the first ticket of this module is the window alone so that the rest can be proven one kind at
//! a time. What it does owe is the still of that button once it is down, which is why it is made
//! supplying its own (see `pin_taskbar::supply_the_stills_of_this_window`).

use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, WPARAM};
use windows::Win32::System::Com::{CoCreateInstance, CLSCTX_INPROC_SERVER};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Shell::{ITaskbarList, TaskbarList};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, GetWindowLongPtrW, IsIconic, IsWindowVisible, MoveWindow,
    RegisterClassExW, SendMessageW, SetWindowLongPtrW, SetWindowPos, ShowWindow, GWL_EXSTYLE,
    ICON_BIG, ICON_SMALL, SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER,
    SW_HIDE, WINDOW_EX_STYLE, WINDOW_STYLE, WM_SETICON, WNDCLASSEXW, WS_CLIPCHILDREN,
    WS_EX_APPWINDOW, WS_EX_LAYERED, WS_EX_TOOLWINDOW, WS_MINIMIZEBOX, WS_POPUP, WS_SYSMENU,
};

use super::forget_layered_surface;
use super::window_proc;
use super::ScreenRegion;

/// The class the pin's own window is made from, kept apart from the preview's so that a window the
/// Shell is asked about is a window of the pin's rather than a hover's.
const REAL_PIN_CLASS: PCWSTR = w!("RustHoverPreviewPin");

/// What the window says on the taskbar while it has no file to name. A pin names its own file as soon
/// as it is up (see `pin_taskbar::set_pin_taskbar_title`, which is the same name written here).
const REAL_PIN_TITLE: PCWSTR = w!("Rust Preview");

/// The styles a pin's own window is made with.
///
/// `WS_POPUP`: the pin's chrome is drawn by this app, not by Windows, so there is no caption of the
/// platform's to wear around the picture. `WS_SYSMENU | WS_MINIMIZEBOX`: the Shell's own menu on the
/// window's taskbar button — Close, Minimize — is a gesture on a window the user is meant to be able
/// to treat like any other, and a window without them wears a button that refuses both.
///
/// `WS_EX_LAYERED`: the pin's corners and the shadow around its chrome are alpha, and a layered
/// window is a window in every other respect, including activation (see `real_pin_style`).
///
/// `WS_EX_APPWINDOW`: a taskbar button asked for by the window itself rather than inferred from what
/// owns it, which is the button this window owes and the one the stand-in used to fake.
///
/// `WS_CLIPCHILDREN`: the chrome's strips are this window's children on every road (see
/// `pin_chrome_strips`). Without this bit this window's paint covers the client area whole, children
/// included, so the chrome would be wiped over at the pin's own repaint cadence — measured: the band
/// showed the pin's flat colour with nothing of the chrome in it. With it, the paint stops at the
/// strips and they are left standing.
///
/// **What is missing is the answer.** `WS_EX_TOOLWINDOW` is what keeps a window out of Alt+Tab and
/// out of the taskbar; `WS_EX_NOACTIVATE` is what refuses it the focus; `WS_EX_TOPMOST` is a band,
/// and the band is the setting's (see `band_place`).
fn real_pin_style() -> (WINDOW_STYLE, WINDOW_EX_STYLE) {
    (
        WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN,
        WS_EX_LAYERED | WS_EX_APPWINDOW,
    )
}

/// Update `WS_EX_APPWINDOW` and sync Shell taskbar tab via `ITaskbarList` if visible, never hiding
/// a live window (`SW_HIDE`/`SW_SHOWNOACTIVATE` unmaps/flashes live video hosts).
pub(super) unsafe fn write_the_pin_window_appwindow(hwnd: HWND, app_window: bool) {
    if unsafe { set_an_ex_style(hwnd, WS_EX_APPWINDOW, app_window) } {
        unsafe { ask_the_window_to_re_read_its_style(hwnd) };
        if unsafe { IsWindowVisible(hwnd) }.as_bool() {
            unsafe { sync_taskbar_tab(hwnd, app_window) };
        }
    }
}

/// Update `WS_EX_APPWINDOW` and sync Shell taskbar tab without hiding a visible window.
pub(super) unsafe fn set_the_pin_window_appwindow(hwnd: HWND, app_window: bool) {
    unsafe { write_the_pin_window_appwindow(hwnd, app_window) };
}

// Non-hiding Shell taskbar button sync for already-visible windows (fails soft if COM uninitialized).
pub(super) unsafe fn sync_taskbar_tab(hwnd: HWND, app_window: bool) {
    let list: ITaskbarList =
        match unsafe { CoCreateInstance(&TaskbarList, None, CLSCTX_INPROC_SERVER) } {
            Ok(list) => list,
            Err(_) => return,
        };
    if unsafe { list.HrInit() }.is_err() {
        return;
    }
    if app_window {
        let _ = unsafe { list.AddTab(hwnd) };
    } else {
        let _ = unsafe { list.DeleteTab(hwnd) };
    }
}

/// Give a `WS_EX_TOOLWINDOW` window of this app's the taskbar entry it is owed while the Shell has
/// it minimized, and take that entry back when it comes up.
///
/// **The hover's preview window is a tool window**, which is what keeps it out of the taskbar and
/// Alt+Tab while it is only a hover. The Shell still minimizes it with the desktop (`Win`+`D`), and
/// a minimized window is one the user looks for in the taskbar: while it is iconic it wears
/// `WS_EX_APPWINDOW` and not `WS_EX_TOOLWINDOW` and its tab is added, and once it is up again the
/// two bits are restored and the tab removed.
///
/// **A window standing as its ordinary self is asked for nothing**: the bits are read first and the
/// style re-read and the Shell's list are paid only where a bit changed, so a tick of a preview
/// window that is not minimized costs one `IsIconic` and no COM or `SetWindowPos`.
pub(super) unsafe fn sync_hidden_window_taskbar_when_minimized(hwnd: HWND) {
    let iconic = unsafe { IsIconic(hwnd) }.as_bool();
    let changed = if iconic {
        let cleared = unsafe { set_an_ex_style(hwnd, WS_EX_TOOLWINDOW, false) };
        let set = unsafe { set_an_ex_style(hwnd, WS_EX_APPWINDOW, true) };
        cleared || set
    } else {
        let set = unsafe { set_an_ex_style(hwnd, WS_EX_TOOLWINDOW, true) };
        let cleared = unsafe { set_an_ex_style(hwnd, WS_EX_APPWINDOW, false) };
        set || cleared
    };
    if changed {
        unsafe { ask_the_window_to_re_read_its_style(hwnd) };
        unsafe { sync_taskbar_tab(hwnd, iconic) };
    }
}

/// The windows whose taskbar bit this run has paid a show for: the one thing that road does that a
/// style write behind a visible window's back cannot (see `set_the_pin_window_appwindow`).
#[cfg(test)]
static APPWINDOW_SHOWS: std::sync::Mutex<Vec<isize>> = std::sync::Mutex::new(Vec::new());

/// The shows this run has put a window down and up again for (see `set_the_pin_window_appwindow`).
#[cfg(test)]
pub(super) fn the_appwindow_shows() -> Vec<isize> {
    APPWINDOW_SHOWS
        .lock()
        .map(|shown| shown.clone())
        .unwrap_or_default()
}

/// Forget the shows paid before a test (see `APPWINDOW_SHOWS`).
#[cfg(test)]
pub(super) fn forget_the_appwindow_shows() {
    if let Ok(mut shown) = APPWINDOW_SHOWS.lock() {
        shown.clear();
    }
}

/// Put a bit of the pin window's extended style on or off, answering whether it changed.
///
/// **A style of zero is a style, and not a window that has gone.** The pin's own window wears one
/// extended bit at a time on some roads — the app-window bit alone, the layered bit alone — so
/// clearing it leaves nothing at all, and an early answer for that case is a bit nothing ever puts
/// back (see `set_the_pin_window_appwindow`).
unsafe fn set_an_ex_style(hwnd: HWND, bit: WINDOW_EX_STYLE, on: bool) -> bool {
    let style = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) };
    let wanted = if on {
        style | bit.0 as isize
    } else {
        style & !(bit.0 as isize)
    };
    if wanted == style {
        return false;
    }

    let _ = unsafe { SetWindowLongPtrW(hwnd, GWL_EXSTYLE, wanted) };
    true
}

/// A style is not a thing a window is told about live: without being asked to re-read it, a window
/// keeps presenting the surface it was made with, and the Shell goes on listing it as it was.
unsafe fn ask_the_window_to_re_read_its_style(hwnd: HWND) {
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
        )
    };
}

/// The pin's own window, where one has been made.
static REAL_PIN_HWND: AtomicIsize = AtomicIsize::new(0);

static REAL_PIN_CLASS_REGISTERED: Once = Once::new();

/// The class is registered the first time a pin asks for a window of its own, rather than at the
/// loop's start: a run that never pins a picture has no reason to have one, and a class registered
/// on the road that needs it cannot be out of step with the styles its window is made with.
unsafe fn register_real_pin_class() {
    REAL_PIN_CLASS_REGISTERED.call_once(|| {
        let hinstance = GetModuleHandleW(None).expect("the module's own handle");
        let icon = unsafe { crate::app::app_icon::app_icon() };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(window_proc),
            hInstance: hinstance.into(),
            hIcon: icon,
            hIconSm: icon,
            lpszClassName: REAL_PIN_CLASS,
            ..Default::default()
        };
        RegisterClassExW(&class);
    });
}

/// Stand a window of the test's own as the pin's own window: what a test needs to ask a road which
/// window it acts on without putting a real pin on the user's desktop.
#[cfg(test)]
pub(super) fn stand_real_pin_window_for_a_test(hwnd: Option<HWND>) {
    REAL_PIN_HWND.store(hwnd.map_or(0, |hwnd| hwnd.0 as isize), Ordering::SeqCst);
}

/// The pin's own window, or nothing where it has not been made: asked by a road that only wants to
/// know whether there is one.
pub(super) fn real_pin_window() -> Option<HWND> {
    let hwnd = REAL_PIN_HWND.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// The pin's own window, made where there is none and put at the box the pin says, off the screen.
///
/// The window is made hidden and at the pin's box, so that the first show paints into a window that
/// is already the right size: a layered window shown before its first paint is a window with nothing
/// in it, and what it would show is the surface it does not have (see `show_pinned_window` for the
/// same bargain made by the preview's window).
pub(super) unsafe fn real_pin_window_at(window: ScreenRegion) -> Option<HWND> {
    let width = (window.2 - window.0).max(1);
    let height = (window.3 - window.1).max(1);

    if let Some(hwnd) = real_pin_window() {
        let _ = MoveWindow(hwnd, window.0, window.1, width, height, false);
        // Kept with the window rather than made once: a take-up that finds them gone — a test
        // that stood the window without them — stands them again (see `take_the_strips_up`).
        unsafe { super::pin_chrome_strips::take_the_strips_up(hwnd) };
        // And so is the drop it answers for: a window made before this app asked is a window the
        // Shell still refuses files at (see `pin_drop::take_files_dropped_on`).
        unsafe { super::pin_drop::take_files_dropped_on(hwnd) };
        return Some(hwnd);
    }

    register_real_pin_class();
    let (style, ex_style) = real_pin_style();
    let hinstance = GetModuleHandleW(None).ok()?;
    let hwnd = CreateWindowExW(
        ex_style,
        REAL_PIN_CLASS,
        REAL_PIN_TITLE,
        style,
        window.0,
        window.1,
        width,
        height,
        None,
        None,
        hinstance,
        None,
    )
    .ok()?;

    REAL_PIN_HWND.store(hwnd.0 as isize, Ordering::SeqCst);

    // The window's own icon, both sizes: the small one is what a taskbar button draws, and the
    // large one what anything listing the window as a window draws.
    let icon = unsafe { crate::app::app_icon::app_icon() };
    let icon = LPARAM(icon.0 as isize);
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_BIG as usize), icon) };
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_SMALL as usize), icon) };

    // **The window that wears the button is the one that says it supplies the still of it.** What the
    // Shell draws the hover of a window that is down from is the bitmap the app hands it, and a window
    // that never said it would supply one is asked for nothing — the hover falls back to the icon (see
    // `pin_taskbar::supply_the_stills_of_this_window`, `pin_film_host::keep_the_pins_picture_for_the_taskbar`).
    unsafe { super::pin_taskbar::supply_the_stills_of_this_window(hwnd) };
    // The chrome the pin is carried in is made with the window that carries it, on every road —
    // a hosted film, a park, a cover, FFmpeg's player, or this app's own picture — and kept for
    // the window's life (see `pin_chrome_strips`).
    unsafe { super::pin_chrome_strips::take_the_strips_up(hwnd) };
    // A file dragged onto a pin is the pin's to show, which the Shell is told while the window is
    // this frame's: a window that never said it takes files is one a drop is refused at, with no
    // message to it at all (see `pin_drop::take_files_dropped_on`).
    unsafe { super::pin_drop::take_files_dropped_on(hwnd) };
    Some(hwnd)
}

/// Take the pin's own window down: hidden but kept, the way the preview's window is kept between
/// hovers. A window that is kept holds its class, its styles and its place, and a pin taken up again
/// is the same window rather than one made and shown in a frame.
pub(super) unsafe fn hide_real_pin_window() {
    super::pin_info_panel::hide();
    if let Some(hwnd) = real_pin_window() {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }
}

/// Take the pin's own window down for good: destroyed rather than hidden, so the next pin
/// that stands in a window of its own is standing in one made fresh at its take-up — new
/// handle, new chrome strips, no surface or still of the pin that stood in it before.
///
/// **The exception to keeping the window between pins** (`hide_real_pin_window`): a pin
/// switched from holding its document whole in Chromium's viewer back to the page this app
/// draws itself starts fresh, exactly as a pin taken up on a hover after the last one was
/// closed by hand — the window the viewer stood in, and everything made with it or into it
/// for that pin, goes with the mode rather than being repainted into the next pin, whose
/// every regression a kept window would carry is the full pin's own (see the preview loop's
/// repin ask). Asked only where the pin it stood for has ended, and only on the thread that
/// made it: the loop's own, which is where a take-up makes the next one.
///
/// # Safety
///
/// The handle is this app's own window, made on the calling thread; destroying it and
/// clearing the slot are the whole of it, and a take-up that finds no window stands one
/// again (`real_pin_window_at`), strips and all.
pub(super) unsafe fn destroy_real_pin_window() {
    if let Some(hwnd) = real_pin_window() {
        forget_layered_surface(hwnd.0 as isize);
        let _ = DestroyWindow(hwnd);
        REAL_PIN_HWND.store(0, Ordering::SeqCst);
    }
}

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;
    use windows::Win32::Foundation::RECT;
    use windows::Win32::UI::WindowsAndMessaging::{
        DestroyWindow, GetWindowLongPtrW, GetWindowRect, GWL_EXSTYLE, SW_SHOWNOACTIVATE,
        WM_GETICON, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST,
    };

    /// What makes a window a window as far as the Shell is concerned, and what makes it not one: the
    /// styles are the whole answer, and they are the reason a pin cannot be made out of the hover's
    /// window after the fact.
    #[test]
    fn the_pins_own_window_is_listed_and_may_be_activated() {
        let (style, ex) = real_pin_style();

        assert_eq!(
            style & WS_POPUP,
            WS_POPUP,
            "the pin's chrome is this app's, so there is nothing of the platform's to wear"
        );
        assert_eq!(
            style & WS_CLIPCHILDREN,
            WS_CLIPCHILDREN,
            "the chrome's strips are this window's children, and an unclipped paint wipes them out"
        );
        assert_eq!(
            ex & WS_EX_LAYERED,
            WS_EX_LAYERED,
            "the pin's edges are alpha"
        );
        assert_eq!(
            ex & WS_EX_APPWINDOW,
            WS_EX_APPWINDOW,
            "the button is the window's own, not a stand-in's"
        );
        assert_eq!(
            ex & WS_EX_TOOLWINDOW,
            WINDOW_EX_STYLE::default(),
            "a tool window is not in Alt+Tab, and a pin must be"
        );
        assert_eq!(
            ex & WS_EX_NOACTIVATE,
            WINDOW_EX_STYLE::default(),
            "a pin may be activated by the press that lands on it"
        );
        assert_eq!(
            ex & WS_EX_TOPMOST,
            WINDOW_EX_STYLE::default(),
            "the band is the setting's to put on, not the style's to start in"
        );
    }

    /// A window destroyed for a fresh start is made again at the next take-up: the slot is
    /// cleared with it, and the road that stands a pin's window (`real_pin_window_at`) makes
    /// the next one where there is none, as it does for the first pin of a run.
    #[test]
    fn a_destroyed_pin_window_is_made_again_at_the_next_take_up() {
        use windows::Win32::UI::WindowsAndMessaging::IsWindow;

        let _room = the_room_to_itself();

        let box_ = (-20000, -20000, -19680, -19760);
        let hwnd = unsafe { real_pin_window_at(box_) }.expect("the pin's own window");

        unsafe { destroy_real_pin_window() };

        assert!(
            real_pin_window().is_none(),
            "the slot is cleared with the window, so no road is answered with a handle that is gone"
        );
        assert!(
            !unsafe { IsWindow(hwnd) }.as_bool(),
            "and the window itself is gone, not hidden: nothing of it is left standing"
        );

        let made_again =
            unsafe { real_pin_window_at(box_) }.expect("the pin's own window, made again");
        assert!(
            unsafe { IsWindow(made_again) }.as_bool(),
            "and the next take-up stands in a window made fresh, the way the first pin's was"
        );

        unsafe {
            let _ = DestroyWindow(made_again);
        }
        REAL_PIN_HWND.store(0, Ordering::SeqCst);
    }

    /// A pin that is taken down is a window taken off the screen, and the style a take-down writes is
    /// the hover's: `WS_EX_NOACTIVATE` is what keeps a preview from taking the caret out of a name being
    /// typed, and it is the one thing a pin's own window must never wear. The window is kept between
    /// pins rather than made again (see `hide_real_pin_window`), so a take-down that stamped it left
    /// every pin of the run after the first refusing the very press that is meant to raise it: the style
    /// is asked of the window rather than of the asker, and a window Windows will not activate is a
    /// window no click brings to the front.
    #[test]
    fn a_taken_down_pin_leaves_its_own_window_one_a_click_may_activate() {
        use super::super::pin_model::pin_set_focusable;

        let _room = the_room_to_itself();

        let box_ = (-20000, -20000, -19680, -19760);
        let hwnd = unsafe { real_pin_window_at(box_) }.expect("the pin's own window");

        let keeps_out_of_the_keyboard = |hwnd: HWND| unsafe {
            let ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE) as u32;
            WINDOW_EX_STYLE(ex) & WS_EX_NOACTIVATE
        };

        assert_eq!(keeps_out_of_the_keyboard(hwnd), WINDOW_EX_STYLE::default());

        // What `end_pin` asks of the window it takes down: the style goes on and the window is kept.
        unsafe { pin_set_focusable(hwnd, false) };
        assert_eq!(
            keeps_out_of_the_keyboard(hwnd),
            WINDOW_EX_STYLE::default(),
            "the pin's own window is the Shell's to activate, so a take-down leaves it as it was made"
        );

        // And the style is still the hover's to ask for: the same window, stood as no pin's at all,
        // wears it, which is what makes the answer above about the window rather than about the call.
        stand_real_pin_window_for_a_test(None);
        unsafe { pin_set_focusable(hwnd, false) };
        assert_ne!(
            keeps_out_of_the_keyboard(hwnd),
            WINDOW_EX_STYLE::default(),
            "a window that is no pin's own is the hover's to keep out of the keyboard"
        );

        unsafe {
            let _ = DestroyWindow(hwnd);
        }
        REAL_PIN_HWND.store(0, Ordering::SeqCst);
    }

    /// **The show a taskbar bit costs leaves the window where it stands.** A window put down and up
    /// again so the Shell reads its button is a window that keeps the box it was placed in — what
    /// moves is whether the Shell lists it, not where it is (see `set_the_pin_window_appwindow`).
    #[test]
    fn the_put_down_that_re_reads_a_button_leaves_the_window_where_it_stands() {
        let _room = the_room_to_itself();

        let box_ = (-20000, -20000, -19680, -19760);
        let hwnd = unsafe { real_pin_window_at(box_) }.expect("the pin's own window");
        let _ = unsafe { ShowWindow(hwnd, SW_SHOWNOACTIVATE) };

        let mut before = RECT::default();
        assert!(
            unsafe { GetWindowRect(hwnd, &mut before) }.is_ok(),
            "the stand's window is a window, so its box is readable"
        );

        // Toggling WS_EX_APPWINDOW on a visible window updates style without SW_HIDE/SW_SHOWNOACTIVATE.
        forget_the_appwindow_shows();
        unsafe { set_the_pin_window_appwindow(hwnd, false) };

        assert!(
            the_appwindow_shows().is_empty(),
            "updating WS_EX_APPWINDOW on a visible window must not hide/re-show it"
        );
        assert_eq!(
            WINDOW_EX_STYLE(unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) } as u32)
                & WS_EX_APPWINDOW,
            WINDOW_EX_STYLE::default(),
            "WS_EX_APPWINDOW cleared"
        );
        assert!(
            unsafe { IsWindowVisible(hwnd) }.as_bool(),
            "the window stays visible throughout"
        );
        let mut after = RECT::default();
        assert!(
            unsafe { GetWindowRect(hwnd, &mut after) }.is_ok(),
            "and the box is readable after the show as before it"
        );
        assert_eq!(
            (after.left, after.top, after.right, after.bottom),
            (before.left, before.top, before.right, before.bottom),
            "the box the hand left is where the show is played out: nothing of the pin is moved"
        );

        unsafe {
            let _ = DestroyWindow(hwnd);
        }
        REAL_PIN_HWND.store(0, Ordering::SeqCst);
    }

    /// The styles above are the styles of the window that is actually made: a plain `STATIC` window
    /// created with them would prove the constants and nothing about this module. A pin with no
    /// hosted FFmpeg film over it is the layered window it always was.
    #[test]
    fn the_window_the_module_makes_wears_them() {
        // The window is the process's one pin window and the slot it stands in is cleared at the end:
        // another test holding the lock while it asks for the same window is a test handed a handle
        // this one took away, so the two are one at a time like every other stand of a pin
        // (see `PIN_TESTS_ONE_AT_A_TIME`).
        let _room = the_room_to_itself();

        let box_ = (-20000, -20000, -19680, -19760);
        let hwnd = unsafe { real_pin_window_at(box_) }.expect("the pin's own window");

        let ex = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) } as u32;
        let ex = WINDOW_EX_STYLE(ex);

        assert_eq!(ex & WS_EX_APPWINDOW, WS_EX_APPWINDOW);
        assert_eq!(ex & WS_EX_LAYERED, WS_EX_LAYERED);
        assert_eq!(ex & WS_EX_TOOLWINDOW, WINDOW_EX_STYLE::default());
        assert_eq!(ex & WS_EX_NOACTIVATE, WINDOW_EX_STYLE::default());

        let icon =
            unsafe { SendMessageW(hwnd, WM_GETICON, WPARAM(ICON_BIG as usize), LPARAM(0)).0 };
        assert_ne!(icon, 0, "the window has its big icon set");
        let icon_sm =
            unsafe { SendMessageW(hwnd, WM_GETICON, WPARAM(ICON_SMALL as usize), LPARAM(0)).0 };
        assert_ne!(icon_sm, 0, "the window has its small icon set");

        unsafe {
            let _ = DestroyWindow(hwnd);
        }
        REAL_PIN_HWND.store(0, Ordering::SeqCst);
    }
}
