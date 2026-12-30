//! The pin's own top-level window (`RustHoverPreviewPin`): the Shell-visible window a pin stands in
//! instead of the hover's preview window.
//!
//! WHY a second window: Windows reads window styles (taskbar button, Alt+Tab, activation on click)
//! once at `CreateWindowExW`. The hover preview window is a non-activating tool window
//! (`WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE`) so a hover under a pointer renaming a file never steals
//! focus. A pin must be activatable, listed, minimized and restored, so it cannot reuse that
//! window; it is made `WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN` with
//! `WS_EX_LAYERED | WS_EX_APPWINDOW` and no `WS_EX_TOPMOST` in the styles (`pin_lifecycle::band_place`
//! applies the setting's TOPMOST/NOTOPMOST band when shown).
//!
//! It shares `window_proc.rs::window_proc` (presses, keys, drops, `WM_MOVE` ->
//! `pin_chrome_strips::follow_the_pin`) and carries neither a taskbar stand-in (`WS_EX_APPWINDOW`
//! gives it its own button) nor a mirrored still while up (the Shell thumbnails the window itself).
//! Own children: `pin_chrome_strips` strips. Drop target:
//! `pin_drop::take_files_dropped_on`. Taskbar hover stills:
//! `pin_taskbar::supply_the_stills_of_this_window`.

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

/// Window class of the pin's own window; distinct from the hover preview class
/// (`event_loop.rs::PREVIEW_CLASS`) so the Shell sees a pin's window, not a hover's.
const REAL_PIN_CLASS: PCWSTR = w!("RustHoverPreviewPin");

/// Default title of the pin window until `pin_taskbar::set_pin_taskbar_title` writes the pinned
/// file name; same fallback string as `pin_taskbar::taskbar_title_for` (`Rust Preview`).
const REAL_PIN_TITLE: PCWSTR = w!("Rust Preview");

/// Styles of the pin's own window: a borderless popup (chrome is this app's), an activatable
/// non-tool `WS_EX_APPWINDOW` window in Alt+Tab and on the taskbar, layered for alpha edges,
/// clipping child strips.
///
/// CONTRACT (asserted by `the_pins_own_window_is_listed_and_may_be_activated`):
/// - `WS_POPUP`: no platform caption/border around the picture.
/// - `WS_SYSMENU | WS_MINIMIZEBOX`: Shell taskbar-button menu offers Close/Minimize.
/// - `WS_CLIPCHILDREN`: without it the pin's own paint covers the client area including the chrome
///   strips (measured: band showed flat pin colour, no chrome); with it the strips survive repaint.
/// - `WS_EX_LAYERED`: corners/shadow are per-pixel alpha (still a normal window, including activation).
/// - `WS_EX_APPWINDOW`: the window owns a taskbar button instead of a stand-in faking one.
///
/// Omitted on purpose: `WS_EX_TOOLWINDOW` (would drop Alt+Tab/taskbar), `WS_EX_NOACTIVATE` (must
/// be activatable by its press), `WS_EX_TOPMOST` (`pin_lifecycle::band_place` sets the band).
fn real_pin_style() -> (WINDOW_STYLE, WINDOW_EX_STYLE) {
    (
        WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN,
        WS_EX_LAYERED | WS_EX_APPWINDOW,
    )
}

/// Set or clear `WS_EX_APPWINDOW` on `hwnd`; on change re-read the style
/// (`ask_the_window_to_re_read_its_style`) and, if the window is visible, add/remove its Shell
/// taskbar tab (`sync_taskbar_tab`).
///
/// GOTCHA: never hide/re-show the window to force the Shell to re-read the bit —
/// `SW_HIDE`/`SW_SHOWNOACTIVATE` unmap/flash a live video host.
pub(super) unsafe fn write_the_pin_window_appwindow(hwnd: HWND, app_window: bool) {
    if unsafe { set_an_ex_style(hwnd, WS_EX_APPWINDOW, app_window) } {
        unsafe { ask_the_window_to_re_read_its_style(hwnd) };
        if unsafe { IsWindowVisible(hwnd) }.as_bool() {
            unsafe { sync_taskbar_tab(hwnd, app_window) };
        }
    }
}

/// Alias of `write_the_pin_window_appwindow` (same effect); kept for callers and tests using this
/// name.
pub(super) unsafe fn set_the_pin_window_appwindow(hwnd: HWND, app_window: bool) {
    unsafe { write_the_pin_window_appwindow(hwnd, app_window) };
}

// Add (`app_window`) or delete the Shell taskbar tab for `hwnd` via `ITaskbarList`; fails soft (no-op)
// if COM/TaskbarList is unavailable or `HrInit` fails. Caller has checked visibility.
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

/// Give a `WS_EX_TOOLWINDOW` hover-preview window its taskbar entry while the Shell minimizes it
/// (`Win`+`D` makes it iconic) and take the entry back when restored.
///
/// CONTRACT: iconic -> clear `WS_EX_TOOLWINDOW`, set `WS_EX_APPWINDOW`, add tab; non-iconic -> set
/// `WS_EX_TOOLWINDOW`, clear `WS_EX_APPWINDOW`, delete tab. Writes happen only when a bit changes,
/// then `ask_the_window_to_re_read_its_style` + `sync_taskbar_tab(hwnd, iconic)`. Steady state (not
/// iconic, bits already tool/non-app): one `IsIconic` and two style reads, no COM, no `SetWindowPos`.
/// GOTCHA: the non-iconic branch unconditionally restores TOOLWINDOW/APPWINDOW — call only with the
/// hover preview window (`event_loop.rs` caller), never the real pin window.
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

/// TEST-ONLY scaffolding: expected list of windows hidden/re-shown for a taskbar-bit change. Never
/// pushed to since `write_the_pin_window_appwindow` updates the style live, so
/// `the_appwindow_shows()` is always empty; tests only assert emptiness.
#[cfg(test)]
static APPWINDOW_SHOWS: std::sync::Mutex<Vec<isize>> = std::sync::Mutex::new(Vec::new());

/// Shows recorded since `forget_the_appwindow_shows`; always empty (`APPWINDOW_SHOWS` never written).
#[cfg(test)]
pub(super) fn the_appwindow_shows() -> Vec<isize> {
    APPWINDOW_SHOWS
        .lock()
        .map(|shown| shown.clone())
        .unwrap_or_default()
}

/// Clear `APPWINDOW_SHOWS` before a test.
#[cfg(test)]
pub(super) fn forget_the_appwindow_shows() {
    if let Ok(mut shown) = APPWINDOW_SHOWS.lock() {
        shown.clear();
    }
}

/// Toggle one extended-style bit on `hwnd`, returning whether it changed.
///
/// GOTCHA: no `style == 0` early return here (unlike `pin_model.rs::pin_set_focusable`): a window
/// legitimately carrying only this one ex bit becomes ex style 0 when the bit is cleared, and a
/// guard treating 0 as an error would leave the bit set with nothing to clear it. Only
/// `wanted == style` is no-change. Writes ignore `SetWindowLongPtrW` result (returns intended
/// change, callers re-read/sync regardless).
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

/// Re-read extended style after a direct `SetWindowLongPtrW` write: `SetWindowPos` with
/// `SWP_FRAMECHANGED` and no move/size/z-order/activate.
/// WHY: a style written behind a window's back is not presented until re-read, and the Shell keeps
/// listing the window as it was.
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

/// Handle of the pin's own window; `0` until `real_pin_window_at` creates it, cleared by
/// `destroy_real_pin_window` and `stand_real_pin_window_for_a_test(None)`.
static REAL_PIN_HWND: AtomicIsize = AtomicIsize::new(0);

static REAL_PIN_CLASS_REGISTERED: Once = Once::new();

/// Register `REAL_PIN_CLASS` once on first `real_pin_window_at`: class carries `window_proc`, the
/// module instance, and the app icon at both sizes (`crate::app::app_icon::app_icon`).
/// WHY lazy: a run that never pins creates no class/window, and registration cannot drift from the
/// styles its window is made with.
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

/// Test seam: store `hwnd` (`None` -> 0) in `REAL_PIN_HWND` so roads asking for the pin's own
/// window act on a test window without creating a real pin on the desktop.
#[cfg(test)]
pub(super) fn stand_real_pin_window_for_a_test(hwnd: Option<HWND>) {
    REAL_PIN_HWND.store(hwnd.map_or(0, |hwnd| hwnd.0 as isize), Ordering::SeqCst);
}

/// Current real pin window handle, or `None` when `REAL_PIN_HWND` is 0.
pub(super) fn real_pin_window() -> Option<HWND> {
    let hwnd = REAL_PIN_HWND.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// Return the pin's own window, creating it hidden at `window` (`ScreenRegion`: left, top, right,
/// bottom) when `REAL_PIN_HWND` is empty; the reuse path moves it and re-applies strips + drop
/// target.
///
/// WHY hidden and pre-sized: a layered window shown before its first paint displays an empty
/// surface; creating at the pin's box lets the first show paint into a right-sized window (same
/// bargain as `pin_lifecycle::show_pinned_window` for the preview window).
pub(super) unsafe fn real_pin_window_at(window: ScreenRegion) -> Option<HWND> {
    let width = (window.2 - window.0).max(1);
    let height = (window.3 - window.1).max(1);

    if let Some(hwnd) = real_pin_window() {
        let _ = MoveWindow(hwnd, window.0, window.1, width, height, false);
        // Re-assert both per-window hooks on reuse: strips are kept with the window, not made once,
        // so missing ones (e.g. destroyed with a test window) are remade (`take_the_strips_up`).
        unsafe { super::pin_chrome_strips::take_the_strips_up(hwnd) };
        // Drop target too: a window that never called `DragAcceptFiles` is refused drops by the
        // Shell (`pin_drop::take_files_dropped_on`).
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

    // Both icon sizes: small is what a taskbar button draws, large what window listings draw.
    let icon = unsafe { crate::app::app_icon::app_icon() };
    let icon = LPARAM(icon.0 as isize);
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_BIG as usize), icon) };
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_SMALL as usize), icon) };

    // Opt in to supplying the taskbar-hover still (`DWMWA_HAS_ICONIC_BITMAP`): a window that never
    // opted in is asked for nothing and its hover falls back to the icon (see
    // `pin_taskbar::supply_the_stills_of_this_window`, `pin_film_host::keep_the_pins_picture_for_the_taskbar`).
    unsafe { super::pin_taskbar::supply_the_stills_of_this_window(hwnd) };
    // Chrome strips are children of the real pin window, created with it on every road (hosted
    // film, park, cover, FFmpeg player, own picture) and kept for the window's life
    // (`pin_chrome_strips::take_the_strips_up`).
    unsafe { super::pin_chrome_strips::take_the_strips_up(hwnd) };
    // Register the drop target while the window is this frame's: a window that never called
    // `DragAcceptFiles` gets no `WM_DROPFILES` and no cursor change (`pin_drop::take_files_dropped_on`).
    unsafe { super::pin_drop::take_files_dropped_on(hwnd) };
    Some(hwnd)
}

/// Hide the pin's own window and the pin info panel, keeping the window (class, styles, place) for
/// the next pin instead of recreating it. Called on pin teardown/hover hide
/// (`pin_bubble::hide_pinned_windows`, `pin_lifecycle.rs` hide and non-own-window take-up).
pub(super) unsafe fn hide_real_pin_window() {
    super::pin_info_panel::hide();
    if let Some(hwnd) = real_pin_window() {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }
}

/// Destroy the pin's own window for a fresh next take-up (Windows destroys its child strips and
/// owned popups with it): new window, new strips, new surface.
///
/// ORDER/GOTCHA: the exception to keeping the window between pins (`hide_real_pin_window`); called
/// only after the pin ended (`event_loop.rs` repin ask, leaving Full Mode, `!full`). A pin
/// switched from Chromium's full viewer back to this app's drawn page starts fresh rather than
/// inheriting the full pin's window state/strips/surface/still. Runs on the preview loop thread
/// that created the window; `forget_layered_surface` drops its DIB before `DestroyWindow`, then
/// the slot resets to 0 so no road gets a dead handle.
///
/// # Safety
///
/// The handle is this app's own window created on the calling thread; this fn only calls
/// `forget_layered_surface`, `DestroyWindow` and clears `REAL_PIN_HWND`. A later
/// `real_pin_window_at` recreates window, strips and drop target.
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

    /// `real_pin_style()` contracts: popup, clipping children, layered, `WS_EX_APPWINDOW`; never
    /// tool, non-activating or topmost (the Shell decides listing/activation from these styles once,
    /// at creation, so a hover window cannot be turned into a pin after the fact).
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

    /// `destroy_real_pin_window` clears the slot and destroys the window; the next
    /// `real_pin_window_at` creates a fresh one.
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

    /// A take-down must not stamp `WS_EX_NOACTIVATE` on the kept real pin window: `pin_set_focusable`
    /// skips `!focusable` for the window `real_pin_window()` names, so every pin in the run keeps
    /// accepting the press that raises it; stood as no pin's own (`stand_real_pin_window_for_a_test(None)`),
    /// the same handle is the hover's and does take the bit.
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

        // What `end_pin` asks of the window it takes down: `pin_set_focusable(hwnd, false)` is a no-op
        // for the kept real pin window (style unchanged, window kept).
        unsafe { pin_set_focusable(hwnd, false) };
        assert_eq!(
            keeps_out_of_the_keyboard(hwnd),
            WINDOW_EX_STYLE::default(),
            "the pin's own window is the Shell's to activate, so a take-down leaves it as it was made"
        );

        // Same window stood as no pin's at all: the bit is applied, proving the skip is about the
        // window slot and not the call.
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

    /// Updating `WS_EX_APPWINDOW` on a visible window must not hide/re-show it
    /// (`SW_HIDE`/`SW_SHOWNOACTIVATE` unmap/flash live hosts): the bit is cleared in place,
    /// the window stays visible in the same box, and no show is recorded (`the_appwindow_shows`).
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

        // Toggling WS_EX_APPWINDOW on a visible window: style write + SWP_FRAMECHANGED + ITaskbarList
        // tab delete only; no SW_HIDE/SW_SHOWNOACTIVATE, so the box and visibility stay unchanged.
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

    /// `real_pin_window_at` creates the window with `real_pin_style()`'s ex bits (`WS_EX_LAYERED`,
    /// `WS_EX_APPWINDOW`, not tool, not non-activating) and sets both icons (`ICON_BIG`/`ICON_SMALL`
    /// via `WM_SETICON`).
    #[test]
    fn the_window_the_module_makes_wears_them() {
        // The process has one real pin window slot, cleared at the end; another test asking for the
        // same window must not get a handle this one destroyed, so tests serialise through
        // `the_room_to_itself` (`pin_window::PIN_TESTS_ONE_AT_A_TIME`).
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
