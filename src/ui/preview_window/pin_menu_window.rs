//! The standing pin card's menu window: a layered popup of this app's own floating over the
//! screen, because a menu taller than the card would be clipped by the card's own box.
//!
//! The menu is painted with the card's own panel painter (`src/text/pin_chrome/menu.rs`), but in a
//! window of its own placed and sized to the panels; placement is clamped to the display's work
//! area, not the card's box (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint`).
//!
//! Style: `WS_POPUP` + `WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE`
//! (see `pin_menu_window`): never takes focus, never in the taskbar, no input of its own — the card
//! window holds pointer capture while the menu is up (`pin_menu::open_pin_menu`), and presses are
//! answered against the panel rows in screen coordinates (`pin_menu::pinned_menu_press`).
//!
//! GOTCHA: deliberately no `WS_EX_TRANSPARENT` — the pointer must hit-test onto this window. The
//! Explorer hook names the window under the pointer (`PointerTick::of`) and matches `PIN_MENU_HWND`
//! by handle (`src/shell/explorer_hook/window_state.rs::window_is_menu_popup_chrome`), which is what
//! makes a press on a menu row a menu press; a click-through window would leave the hook reading
//! the listing behind it, so a press on Minimize to Bubble would put the pin away and re-hover the
//! file under that row (`pin_lifecycle::bring_a_put_away_pin_back`).
//!
//! Test stand-ins have no preview window (`PREVIEW_HWND == 0`): `pin_menu_window` returns `None`
//! and every road here is a no-op that builds nothing.

use super::*;

/// Window class of the card's menu popup; registered once in
/// `src/ui/preview_window/event_loop.rs` with `pin_menu_proc` as its window procedure.
pub(super) const PIN_MENU_CLASS: PCWSTR = w!("RustHoverPreviewPinMenu");

/// The card's menu window handle, or `0` while no menu window exists.
///
/// Re-export of `crate::app::seam::PIN_MENU_HWND` (shared `Fact<AtomicIsize>`): the Explorer hook
/// reads it lock-free to tell a press on the menu panel from the listing under it
/// (`src/shell/explorer_hook/window_state.rs::pin_menu_window_is_at`). Written here on create /
/// destroy, and cleared on pin end (`src/ui/preview_window/pin_window.rs`).
pub(crate) use crate::app::seam::PIN_MENU_HWND;

/// Paint the card's menu for the current pin state into its layered window, or hide that window
/// when no menu is up.
///
/// State-driven (reads `pinned_menu_geometry`), so every menu exit — row answered, press
/// elsewhere, the Explorer hook's dismiss ask (`pin_menu::take_pin_menu_dismiss`), pin taken down
/// — leaves nothing on screen without its own teardown.
///
/// ORDER: called every loop tick while a pin stands (`src/ui/preview_window/event_loop.rs`) and
/// re-puts the window at `HWND_TOPMOST` each time: the card is raised on its own roads
/// (`pin_lifecycle::raise_pinned_preview`), and a menu left under the card is unreadable rows.
pub(super) unsafe fn render_pin_menu() {
    let Some(paint) = pinned_menu_geometry() else {
        hide_pin_menu_window();
        return;
    };
    let Some(hwnd) = pin_menu_window() else {
        return;
    };

    // The scale the card was laid out at, so the panels' pads, rows and marks match what
    // `pin_chrome::menu_panel_sizes` measured (`paint.dpi / 96`; see `pinned_menu_paint`).
    let scale = paint.dpi as f32 / 96.0;

    // Window = bounding box of the main panel and optional flyout, plus the drop shadow below
    // (`MENU_SHADOW_PIXELS`, scaled) and no more: extra transparent area is composited over the
    // desktop for nothing.
    let shadow = (pin_chrome::MENU_SHADOW_PIXELS * scale).round().max(1.0) as i32;
    let panels = [
        Some(&paint.popup),
        paint.flyout.as_ref().map(|flyout| &flyout.popup),
    ];
    let left = panels
        .iter()
        .flatten()
        .map(|panel| panel.panel.left)
        .min()
        .unwrap_or(0);
    let right = panels
        .iter()
        .flatten()
        .map(|panel| panel.panel.right)
        .max()
        .unwrap_or(0);
    let top = panels
        .iter()
        .flatten()
        .map(|panel| panel.panel.top)
        .min()
        .unwrap_or(0);
    let bottom = panels
        .iter()
        .flatten()
        .map(|panel| panel.panel.bottom)
        .max()
        .unwrap_or(0)
        + shadow;
    let width = (right - left).max(1);
    let height = (bottom - top).max(1);

    let _ = SetWindowPos(
        hwnd,
        HWND_TOPMOST,
        left,
        top,
        width,
        height,
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );

    let Some(bits) = ensure_layered_surface(hwnd.0 as isize, width as u32, height as u32) else {
        return;
    };
    let out = unsafe { std::slice::from_raw_parts_mut(bits, width as usize * height as usize * 4) };
    // UNIT: window-sized 4-byte-per-pixel buffer; zero fill is fully transparent, so only the
    // painted panels and shadow exist over the desktop.
    out.fill(0);

    let Some(palette) = pin_chrome::ChromePalette::current() else {
        return;
    };

    MENU_WINDOW_SURFACE.with(|cell| {
        let mut surface = cell.borrow_mut();
        if surface
            .as_ref()
            .map(|surface| (surface.width, surface.height))
            != Some((width as u32, height as u32))
        {
            *surface = DibSurface::create(width as u32, height as u32);
        }
        let Some(surface) = surface.as_ref() else {
            return;
        };

        // Clear the GDI text scratch: `paint_menu_popup` draws label boxes into `surface` and
        // composites them into `out`.
        let blanked = unsafe {
            std::slice::from_raw_parts_mut(
                surface.bits(),
                surface.width as usize * surface.height as usize * 4,
            )
        };
        blanked.fill(0);

        // Panels are held in screen coordinates (`pinned_menu_paint`), so shift them into this
        // window's client coordinates by the window origin (`menu_popup_shifted`).
        let popup = pin_chrome::menu_popup_shifted(&paint.popup, -left, -top);
        pin_chrome::paint_menu_popup(
            out,
            width,
            &palette,
            &popup,
            &paint.rows,
            paint.hover,
            surface,
            scale,
        );

        // Flyout panel, beside the menu it came from: the panels never overlap, so the second
        // paint composites only into its own panel rect in `out` and leaves the first panel's
        // pixels alone (the shared `surface` scratch is reused for its label boxes).
        if let Some(flyout) = paint.flyout.as_ref() {
            let flyout_popup = pin_chrome::menu_popup_shifted(&flyout.popup, -left, -top);
            pin_chrome::paint_menu_popup(
                out,
                width,
                &palette,
                &flyout_popup,
                &flyout.rows,
                flyout.hover,
                surface,
                scale,
            );
        }
    });

    let Some(mem_dc) = layered_surface_dc(hwnd.0 as isize) else {
        return;
    };
    let dst_point = POINT { x: left, y: top };
    let size = SIZE {
        cx: width,
        cy: height,
    };
    let src_point = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    let _ = UpdateLayeredWindow(
        hwnd,
        None,
        Some(&dst_point),
        Some(&size),
        mem_dc,
        Some(&src_point),
        COLORREF(0),
        Some(&blend),
        ULW_ALPHA,
    );
}

/// The card's menu window, created lazily on the first menu and reused while it exists
/// (`PIN_MENU_HWND`). `render_pin_menu` repositions and resizes it every paint;
/// `hide_pin_menu_window` hides it; `destroy_pin_menu_window` destroys it at pin end.
///
/// CONTRACT: `None` while `PREVIEW_HWND == 0` (no preview window, e.g. a test stand-in), so every
/// caller is a no-op and builds no window.
fn pin_menu_window() -> Option<HWND> {
    if PREVIEW_HWND.load(Ordering::SeqCst) == 0 {
        return None;
    }

    let existing = PIN_MENU_HWND.load(Ordering::SeqCst);
    if existing != 0 {
        return Some(HWND(existing as *mut _));
    }

    let hwnd = unsafe {
        let hinstance = GetModuleHandleW(None).ok()?;
        // No `WS_EX_TRANSPARENT`: the panel must hit-test so `PointerTick::of` names this window
        // and the hook reads a press as a menu row (module doc; `window_is_menu_popup_chrome`).
        CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
            PIN_MENU_CLASS,
            w!("Pinned menu"),
            WS_POPUP,
            0,
            0,
            1,
            1,
            None,
            None,
            hinstance,
            None,
        )
        .ok()?
    };

    PIN_MENU_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
    Some(hwnd)
}

/// Hide the card's menu window if one exists.
///
/// Hidden rather than destroyed, like the bubble's own hide (`pin_bubble::hide_pin_bubble`): the
/// handle and its layered surface stay for reuse by the next `render_pin_menu`, and hiding is
/// safe from a thread that does not own the window.
pub(super) unsafe fn hide_pin_menu_window() {
    let hwnd = PIN_MENU_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return;
    }

    let _ = ShowWindow(HWND(hwnd as *mut _), SW_HIDE);
}

/// Destroy the card's menu window at pin end (`pin_lifecycle::end_pin_beside_the_state`): drop its
/// layered surface and clear `PIN_MENU_HWND`. The next menu creates a new one (`pin_menu_window`).
///
/// GOTCHA: `DestroyWindow` is refused on a thread that does not own the window — the watchdog's
/// pin end runs on its own thread (`src/ui/preview_window/pin_window.rs`) — so that road only hides.
pub(super) unsafe fn destroy_pin_menu_window() {
    let hwnd = PIN_MENU_HWND.swap(0, Ordering::SeqCst);
    if hwnd == 0 {
        return;
    }
    forget_layered_surface(hwnd);
    let window = HWND(hwnd as *mut _);
    if windows::Win32::UI::WindowsAndMessaging::DestroyWindow(window).is_err() {
        // Off-owner thread (watchdog): `DestroyWindow` refused, hiding is the most it may do.
        let _ = ShowWindow(window, SW_HIDE);
    }
}

/// Window procedure of the menu popup: default handling only (`DefWindowProcW`).
///
/// The window takes no input: the card holds pointer capture while the menu is up
/// (`pin_menu::open_pin_menu`), so presses are answered there against the panel rows
/// (`pin_menu::pinned_menu_press`).
pub(super) unsafe extern "system" fn pin_menu_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    DefWindowProcW(hwnd, msg, wparam, lparam)
}
