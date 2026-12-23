//! The windows the pin's chrome and overlays are carried in.
//!
//! **Why they exist.** The pin's film is drawn by its host — a window of the desktop's standing at
//! the whole of the band (`pin_film_host`) — and that window composites over the layered surface the
//! pin paints. So the moment the film began to draw, it stood over the caption and the transport. The
//! pin's bitmap therefore paints no chrome at all — only its alpha-1 claim on the chrome's rows, which
//! keeps every press on them the pin's (see `render_pinned_preview_at`) — and the chrome has windows
//! of its own: layered children of the pin's window, placed at the strips the chrome is painted in,
//! which composite over whatever stands in the band — the film, the cover, or this app's own picture.
//!
//! **The volume popup needs one for the same reason.** It is painted into the pin's own surface too,
//! but over a hosted film that surface is under the child, so the panel was invisible while its
//! pixels still took the press. Its strip is a third one, covering only the popup's footprint, and
//! it stands over the film while the popup is open.
//!
//! **A caption tooltip over a document viewer is the popup of its own placement**: in Full Mode
//! Chromium's viewer stands over the pin's band below the caption, so the panel is carried in a
//! layered popup owned by the pin, placed above the caption button (above the pin window) or
//! horizontally beside it when the work area has no room above (see `the_tooltip_popup_at` and
//! `show_the_tooltip`).
//!
//! **What they carry, and when.** Their surfaces are what the pin paints — the caption's strip, the
//! transport's, and the volume popup's footprint, taken as they were painted (see `CHROME_SURFACE`,
//! `TRANSPORT_SURFACE` and `VOLUME_SURFACE`) — and each strip is on the screen while the chrome
//! state asks for it, on every road. They belong to the pin's window rather than to any host: made
//! with it, they stand wherever the pin's band is, whatever is drawing in it.
//!
//! **Why they take no input.** They are made disabled, and a disabled child is skipped by
//! `WindowFromPoint`, so a press on the chrome keeps landing on the pin and being answered by its
//! coordinates — the same answer it had when the chrome was only paint (see the note over the
//! host, which is disabled for the same reason). The caption's popup is no child, and a disabled
//! top-level window still takes the press, so it is made `WS_EX_TRANSPARENT` instead (see
//! `the_caption_popup_at`).
//!
//! **Why `UpdateLayeredWindow` and never `SetLayeredWindowAttributes`.** The strips are carried by
//! per-pixel alpha, because the pixels they carry are the pin's own — alpha and all — and the two
//! calls are exclusive on a layered window: once SLWA has been asked of one, ULW fails on it until
//! the layered bit is cleared and set again (measured, as the child-and-layered pair itself was).
//! Nothing here ever asks for SLWA.

use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::Graphics::Gdi::{GetStockObject, HBRUSH, NULL_BRUSH};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetWindowLongPtrW, IsIconic, IsWindow,
    IsWindowVisible, RegisterClassExW, SetWindowLongPtrW, SetWindowPos, ShowWindow,
    GWLP_HWNDPARENT, GWL_STYLE, HWND_NOTOPMOST, HWND_TOP, HWND_TOPMOST, SWP_NOACTIVATE, SWP_NOMOVE,
    SWP_NOSIZE, SWP_NOZORDER, SW_HIDE, SW_SHOWNOACTIVATE, WNDCLASSEXW, WS_CHILD, WS_DISABLED,
    WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TRANSPARENT, WS_POPUP, WS_VISIBLE,
};

use super::*;

use crate::ui::preview_window::pin_trace::note_pin_trace;

/// The class the strips are made from: two windows that draw nothing of their own and take
/// nothing, painted by the pin's paint the way the pin's own surface is. A class of their own
/// rather than the pin window's, for the reason the host has one (see `pin_film_host`).
const STRIP_CLASS: PCWSTR = w!("RustHoverPreviewPinChromeStrip");

/// The default answer is the whole of what a strip does: it draws nothing and takes nothing, and
/// the pixels it shows are this app's own `UpdateLayeredWindow` (see the module doc). The
/// bindings expose `DefWindowProcW` as a Rust-callable function, so the class still needs a
/// system-ABI shim around it.
unsafe extern "system" fn the_default_answer(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// The caption's strip, the transport's, and the volume popup's, where the pin's chrome has
/// windows of its own, and nothing while the pin's window has not taken them up.
static CAPTION_STRIP: AtomicIsize = AtomicIsize::new(0);
static TRANSPORT_STRIP: AtomicIsize = AtomicIsize::new(0);
static VOLUME_STRIP: AtomicIsize = AtomicIsize::new(0);
/// The strip a pinned picture's FPS popup rides in, made for the volume panel's own reason: the
/// pace's panel floats over a band of whatever draws the picture, and a panel painted into the
/// pin's own surface would be under a hosted film (see `pin_chrome_strips`).
static FPS_STRIP: AtomicIsize = AtomicIsize::new(0);
static STRIP_CLASS_REGISTERED: Once = Once::new();

/// The caption's popup, for a pin whose band is a page the Shell composes into the pin, and the pin
/// window that owns it (see `the_caption_popup_at`).
static CAPTION_POPUP: AtomicIsize = AtomicIsize::new(0);
static CAPTION_POPUP_OWNER: AtomicIsize = AtomicIsize::new(0);

/// The caption tooltip's own layered popup, for a pin whose band is a document viewer (see
/// `the_tooltip_popup_at`, `show_the_tooltip` and `place_the_tooltip`).
static TOOLTIP_POPUP: AtomicIsize = AtomicIsize::new(0);
static TOOLTIP_POPUP_OWNER: AtomicIsize = AtomicIsize::new(0);

pub(super) fn caption_strip() -> Option<HWND> {
    let hwnd = CAPTION_STRIP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

pub(super) fn transport_strip() -> Option<HWND> {
    let hwnd = TRANSPORT_STRIP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

pub(super) fn volume_strip() -> Option<HWND> {
    let hwnd = VOLUME_STRIP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// The strip the pace's popup is carried in (see `FPS_STRIP`).
pub(super) fn fps_strip() -> Option<HWND> {
    let hwnd = FPS_STRIP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// What a strip is carried by, read out of the pin in one look: the box the strips are placed at,
/// and whether each strip is the chrome the pin is painting now. It is the same read the paint
/// makes (`pinned_paint`), so what a strip is shown at is what the chrome is drawn at, and what a
/// strip shows is what the chrome is drawn as.
struct TheStripsState {
    /// The pin the strips belong to: the window the caption's popup is owned by and placed against.
    pin: HWND,
    width: i32,
    height: i32,
    caption_height: i32,
    transport_height: i32,
    caption: bool,
    bar: bool,
    /// The footprint the volume popup is drawn in, or nothing while it is closed.
    volume: Option<RECT>,
    /// The footprint the pace's popup is drawn in, or nothing while it is closed (see `PinFps`).
    fps: Option<RECT>,
    /// Whether the caption rides in the popup of its own rather than in a child strip (see
    /// `the_caption_popup_at`).
    over_a_page: bool,
}

fn the_strips_state() -> Option<TheStripsState> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    if pin.collapsed {
        return None;
    }

    let (width, height) = pin.window_size();
    let caption_height = pin.caption;
    let transport_height = pinned_transport_height(pin.dpi, pin.transport_bar);
    let caption = caption_height > 0
        && pin.chrome.caption
        && pin_chrome::caption_fits(width, pin.dpi, pin.frame != PinFrame::None);
    let bar = transport_height > 0 && pin.chrome.bar;
    let volume = pin.volume.open.then(|| {
        pinned_volume_panel(pin).map(|popup| pin_chrome::volume_popup_bounds(&popup, width, height))
    });
    let volume = volume.flatten();
    let fps = pin.fps.open.then(|| {
        pinned_fps_panel(pin).map(|popup| pin_chrome::volume_popup_bounds(&popup, width, height))
    });
    let fps = fps.flatten();

    // **A page the pin draws is a picture the Shell composes into the pin, over the pin's own content
    // and its children with it** (see `pin_page_thumbnail`), so a caption in a child strip of that pin
    // would be under the picture while its buttons still took the press. The kinds whose picture that
    // is are the browser's two, and only where the page does not run: a page that runs is a window of
    // the user's in front of the pin, and the child strip is right for it (see `pin_overlay_chrome`).
    let over_a_page =
        the_caption_rides_in_a_popup(pin.overlay, pin.hides_chrome, current_media_type());

    Some(TheStripsState {
        pin: pin_real_window::real_pin_window()?,
        width,
        height,
        caption_height,
        transport_height,
        caption,
        bar,
        volume,
        fps,
        over_a_page,
    })
}

/// The caption's popup for `pin`, made the first time something asks for it and kept: a window is not
/// made for every paint, and a popup owned by another pin is a caption standing over somebody else's box.
///
///**`WS_EX_TRANSPARENT` is what keeps the press the pin's**: a top-level popup is not skipped by
/// `WindowFromPoint` for being disabled (measured: a disabled `WS_POPUP` ate every press), but a
/// layered window wearing this bit is ignored by hit testing, so a press on the caption's rows falls
/// to the pin underneath and is answered by its coordinates — the drag, the buttons and the
/// double-click reset all as they were when the caption was only paint (see the module doc).
/// `WS_DISABLED` and `WS_EX_NOACTIVATE` stay: the popup takes no keyboard and no focus either.
///
/// The pin owns it through `GWLP_HWNDPARENT`, which is what keeps it over its owner without being
/// raised. An owned window does not inherit its owner's band, so the pin's is mirrored onto it where it
/// is placed (`the_popup_band`, see `place_the_caption_popup`); `HWND_TOP` never, a caption that took
/// the top of the desktop would stand over every window the user has.
unsafe fn the_caption_popup_at(pin: HWND) -> Option<HWND> {
    let mut popup = HWND(CAPTION_POPUP.load(Ordering::SeqCst) as *mut _);
    let standing = popup.0 as isize != 0
        && unsafe { IsWindow(popup) }.as_bool()
        && CAPTION_POPUP_OWNER.load(Ordering::SeqCst) == pin.0 as isize;

    if !standing {
        if unsafe { IsWindow(popup) }.as_bool() {
            let _ = unsafe { DestroyWindow(popup) };
            forget_layered_surface(popup.0 as isize);
            note_pin_trace!("caption popup: destroyed {:#x}", popup.0 as isize);
        }
        CAPTION_POPUP.store(0, Ordering::SeqCst);
        CAPTION_POPUP_OWNER.store(0, Ordering::SeqCst);

        let hinstance = unsafe { GetModuleHandleW(None) }.ok()?;
        popup = unsafe {
            CreateWindowExW(
                WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
                STRIP_CLASS,
                w!("caption popup"),
                WS_POPUP | WS_DISABLED,
                0,
                0,
                1,
                1,
                None,
                None,
                hinstance,
                None,
            )
        }
        .ok()?;
        unsafe { SetWindowLongPtrW(popup, GWLP_HWNDPARENT, pin.0 as isize) };
        CAPTION_POPUP.store(popup.0 as isize, Ordering::SeqCst);
        CAPTION_POPUP_OWNER.store(pin.0 as isize, Ordering::SeqCst);
        note_pin_trace!(
            "caption popup: made {:#x} owned by pin {:#x}",
            popup.0 as isize,
            pin.0 as isize
        );
    }
    Some(popup)
}

fn caption_popup() -> Option<HWND> {
    let hwnd = CAPTION_POPUP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// Take the caption's popup off the screen, keeping it: the gate stopped matching, the pin is not
/// asking for a caption this paint (see `the_strips_state`), or the pin itself is going down — it is
/// the one strip the pin's own window does not carry with it, being a window of the desktop's rather
/// than a child of the pin's (see `hide_pinned_windows`).
pub(super) fn hide_the_caption_popup() {
    let Some(popup) = caption_popup() else {
        return;
    };
    let up = unsafe { GetWindowLongPtrW(popup, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    if up {
        let _ = unsafe { ShowWindow(popup, SW_HIDE) };
        note_pin_trace!("caption popup: hidden {:#x}", popup.0 as isize);
    }
}

/// The caption tooltip's popup: made on the first tooltip that needs a window above a document
/// viewer, kept between tooltips and owned by the pin its window stands over.
///
/// It carries the tooltip panel's own pixels rather than the pin's surface because a full-mode
/// document has Chromium's viewer window over the pin's band: a panel painted into the pin's
/// surface below the caption is under the viewer and unreadable. The popup is a top-level window
/// of the pin's own band, made the same way the caption popup is (`WS_EX_LAYERED |
/// WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT | WS_DISABLED`, owned through
/// `GWLP_HWNDPARENT`), so it takes no input and leaves the pin and viewer's z-order alone.
unsafe fn the_tooltip_popup_at(pin: HWND) -> Option<HWND> {
    if !unsafe { IsWindow(pin) }.as_bool() {
        return None;
    }

    let mut popup = HWND(TOOLTIP_POPUP.load(Ordering::SeqCst) as *mut _);
    let standing = popup.0 as isize != 0
        && unsafe { IsWindow(popup) }.as_bool()
        && TOOLTIP_POPUP_OWNER.load(Ordering::SeqCst) == pin.0 as isize;

    if !standing {
        if unsafe { IsWindow(popup) }.as_bool() {
            let _ = unsafe { DestroyWindow(popup) };
            forget_layered_surface(popup.0 as isize);
            note_pin_trace!("tooltip popup: destroyed {:#x}", popup.0 as isize);
        }
        TOOLTIP_POPUP.store(0, Ordering::SeqCst);
        TOOLTIP_POPUP_OWNER.store(0, Ordering::SeqCst);

        let hinstance = unsafe { GetModuleHandleW(None) }.ok()?;
        popup = unsafe {
            CreateWindowExW(
                WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
                STRIP_CLASS,
                w!("pinned tooltip"),
                WS_POPUP | WS_DISABLED,
                0,
                0,
                1,
                1,
                None,
                None,
                hinstance,
                None,
            )
        }
        .ok()?;
        unsafe { SetWindowLongPtrW(popup, GWLP_HWNDPARENT, pin.0 as isize) };
        TOOLTIP_POPUP.store(popup.0 as isize, Ordering::SeqCst);
        TOOLTIP_POPUP_OWNER.store(pin.0 as isize, Ordering::SeqCst);
        note_pin_trace!(
            "tooltip popup: made {:#x} owned by pin {:#x}",
            popup.0 as isize,
            pin.0 as isize
        );
    }
    Some(popup)
}

fn tooltip_popup() -> Option<HWND> {
    let hwnd = TOOLTIP_POPUP.load(Ordering::SeqCst);
    (hwnd != 0).then_some(HWND(hwnd as *mut _))
}

/// Keep a tooltip panel clear of the mouse cursor where the work area leaves room: a panel whose
/// rectangle would cover the cursor is moved to the cursor's left or right when that fits, or
/// above/below it when a work area too narrow for either side leaves only the vertical room.
fn clear_of_cursor(
    at: (i32, i32),
    size: (i32, i32),
    cursor: Option<(i32, i32)>,
    limits: (i32, i32, i32, i32),
) -> (i32, i32) {
    let (min_x, min_y, max_x, max_y) = limits;
    let (width, height) = size;
    let Some((cursor_x, cursor_y)) = cursor else {
        return at;
    };
    let covers = |x: i32, y: i32| {
        cursor_x >= x && cursor_x < x + width && cursor_y >= y && cursor_y < y + height
    };
    if !covers(at.0, at.1) {
        return at;
    }

    let left = cursor_x - width;
    let right = cursor_x + 1;
    if cursor_y >= at.1 && cursor_y < at.1 + height {
        if left >= min_x {
            return (left, at.1);
        }
        if right <= max_x {
            return (right, at.1);
        }
    }
    let above = cursor_y - height;
    let below = cursor_y + 1;
    if above >= min_y {
        return (at.0, above);
    }
    if below <= max_y {
        return (at.0, below);
    }
    (at.0.clamp(min_x, max_x), at.1.clamp(min_y, max_y))
}

/// Where a caption tooltip panel goes on screen when its pin's band is a document viewer.
///
/// `anchor` is the hovered caption button's rectangle in screen coordinates, `size` the panel's
/// width and height including its shadow, and `work` the monitor work area the pin stands on.
/// The panel goes above the button (and so above the pin's window, clear of the viewer below the
/// caption) while the work area has room there. With no room above — a pin moved to the top edge
/// of its display is the ordinary case — it goes horizontally beside the button, left or right
/// whichever has room, inside the work area and clear of the mouse cursor; `clear_of_cursor` is
/// what keeps a panel clamped by a narrow work area from landing under the pointer.
pub(super) fn place_the_tooltip(
    anchor: RECT,
    size: (i32, i32),
    work: ScreenBounds,
    cursor: Option<(i32, i32)>,
    dpi: u32,
) -> (i32, i32) {
    const EDGE_LOGICAL: f32 = 4.0;
    let gap = pin_chrome::tooltip_gap(dpi);
    let edge = logical_px(dpi, EDGE_LOGICAL);
    let width = size.0.max(1);
    let height = size.1.max(1);
    let min_x = work.left + edge;
    let min_y = work.top + edge;
    let max_x = (work.right - edge - width).max(min_x);
    let max_y = (work.bottom - edge - height).max(min_y);
    let limits = (min_x, min_y, max_x, max_y);

    let above = anchor.top - gap - height;
    if above >= min_y {
        let centred = (anchor.left + anchor.right - width) / 2;
        let at = (centred.clamp(min_x, max_x), above);
        return clear_of_cursor(at, (width, height), cursor, limits);
    }

    let centred_y = anchor.top + (anchor.bottom - anchor.top - height) / 2;
    let y = centred_y.clamp(min_y, max_y);
    let left_x = anchor.left - gap - width;
    let right_x = anchor.right + gap;
    let left_fits = left_x >= min_x;
    let right_fits = right_x <= max_x;
    let x = match (left_fits, right_fits) {
        (true, true) => {
            let left_room = anchor.left - min_x;
            let right_room = max_x - anchor.right;
            if left_room >= right_room {
                left_x
            } else {
                right_x
            }
        }
        (true, false) => left_x,
        (false, true) => right_x,
        (false, false) => {
            let centred = (anchor.left + anchor.right - width) / 2;
            centred.clamp(min_x, max_x)
        }
    };
    clear_of_cursor((x, y), (width, height), cursor, limits)
}

/// Where a caption's text tooltip goes on screen: below the caption strip, centred on the run the
/// pointer is on — the name or the facts — and kept inside the monitor's work area, clear of the
/// cursor where there is room. With no room below the strip it goes above it, and a narrow work
/// area clamps it to the display rather than cutting it off.
///
/// It is the size of the whole wording that is placed, not the pin's box: a fact line longer than
/// the window is still one tooltip, the way a menu panel is held to the display rather than to the
/// window it came out of (see `place_the_tooltip`).
pub(super) fn place_the_text_tooltip(
    anchor: RECT,
    size: (i32, i32),
    work: ScreenBounds,
    cursor: Option<(i32, i32)>,
    dpi: u32,
) -> (i32, i32) {
    const EDGE_LOGICAL: f32 = 4.0;
    let gap = pin_chrome::tooltip_gap(dpi);
    let edge = logical_px(dpi, EDGE_LOGICAL);
    let width = size.0.max(1);
    let height = size.1.max(1);
    let min_x = work.left + edge;
    let min_y = work.top + edge;
    let max_x = (work.right - edge - width).max(min_x);
    let max_y = (work.bottom - edge - height).max(min_y);
    let limits = (min_x, min_y, max_x, max_y);

    let below = anchor.bottom + gap;
    let above = anchor.top - gap - height;
    let y = if below <= max_y {
        below
    } else if above >= min_y {
        above
    } else {
        below.clamp(min_y, max_y)
    };
    let centred = (anchor.left + anchor.right - width) / 2;
    let x = centred.clamp(min_x, max_x);
    clear_of_cursor((x, y), (width, height), cursor, limits)
}

/// Carry a tooltip panel's pixels into its own layered popup and show it at `at` in the pin's own
/// band. Answers whether the pixels were carried into a live popup, so a failed popup can leave
/// the caller's ordinary in-surface tooltip as the fallback.
pub(super) unsafe fn show_the_tooltip(
    pin: HWND,
    pixels: &[u8],
    width: i32,
    height: i32,
    at: (i32, i32),
    always_on_top: bool,
) -> bool {
    if width <= 0 || height <= 0 || pixels.len() < width as usize * height as usize * 4 {
        return false;
    }
    let Some(popup) = (unsafe { the_tooltip_popup_at(pin) }) else {
        return false;
    };
    let Some(bits) = ensure_layered_surface(popup.0 as isize, width as u32, height as u32) else {
        return false;
    };
    unsafe {
        std::ptr::copy_nonoverlapping(pixels.as_ptr(), bits, width as usize * height as usize * 4);
    }
    let Some(mem_dc) = layered_surface_dc(popup.0 as isize) else {
        return false;
    };
    let dst_point = POINT { x: at.0, y: at.1 };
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
    let painted = unsafe {
        UpdateLayeredWindow(
            popup,
            None,
            Some(&dst_point),
            Some(&size),
            mem_dc,
            Some(&src_point),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        )
        .is_ok()
    };
    if !painted {
        return false;
    }
    let band = the_popup_band(always_on_top);
    let _ = unsafe { SetWindowPos(popup, band, at.0, at.1, width, height, SWP_NOACTIVATE) };
    let _ = unsafe { ShowWindow(popup, SW_SHOWNOACTIVATE) };
    note_pin_trace!(
        "tooltip popup: shown {:#x} at {},{}+{}x{} topmost {}",
        popup.0 as isize,
        at.0,
        at.1,
        width,
        height,
        band == HWND_TOPMOST
    );
    true
}

/// Take the tooltip popup off the screen, keeping its window for the next tooltip: a popup
/// nothing asks for left showing is a name over the desktop after the pointer has moved on.
pub(super) fn hide_the_tooltip_popup() {
    let Some(popup) = tooltip_popup() else {
        return;
    };
    let up = unsafe { GetWindowLongPtrW(popup, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    if up {
        let _ = unsafe { ShowWindow(popup, SW_HIDE) };
        note_pin_trace!("tooltip popup: hidden {:#x}", popup.0 as isize);
    }
}

/// Whether a pin's caption rides in a popup of its own rather than in a child strip of the pin's
/// window: the kinds whose band is a page the Shell composes into the pin, and no other.
///
/// The two flags are the pin's own reading of its kind (see `pin_overlay_chrome`), and the kind is
/// asked as well so that a page the pin does not draw — one that runs, standing in front of the pin as
/// a window of the user's — keeps the child strip it always had.
pub(super) fn the_caption_rides_in_a_popup(
    overlay: bool,
    hides_chrome: bool,
    kind: Option<MediaType>,
) -> bool {
    overlay
        && hides_chrome
        && matches!(
            kind,
            Some(MediaType::EngineSvg) | Some(MediaType::EngineFont)
        )
}

/// Where the caption's popup stands for a pin whose client corner is `origin` on the screen: the
/// caption's own rows, in the screen's coordinates (see `place_the_caption_popup`).
fn the_popup_at(
    origin: (i32, i32),
    row: i32,
    width: i32,
    caption_height: i32,
) -> (i32, i32, i32, i32) {
    (
        origin.0,
        origin.1 + row,
        width.max(1),
        caption_height.max(1),
    )
}

/// The band the caption's popup joins: the pin's own, mirrored, because an owned window does not
/// inherit topmost. Never `HWND_TOP` — a caption that took the top of the desktop would stand over
/// every window the user has (see `place_the_caption_popup`).
pub(super) fn the_popup_band(always_on_top: bool) -> HWND {
    if always_on_top {
        HWND_TOPMOST
    } else {
        HWND_NOTOPMOST
    }
}

/// Whether the pin can show its popup at all: a minimized pin, and one not on the screen, leaves a
/// popup of its own standing on the desktop (see `follow_the_pin`).
pub(super) fn the_pin_can_show_it(minimized: bool, visible: bool) -> bool {
    !minimized && visible
}

/// Put the caption's popup at the pin's caption rows, in **screen** coordinates: it is a top-level window
/// owned by the pin, so it travels with the pin on every placement the way the child strip does.
///
/// The rows are the pin's own client pixels — `ClientToScreen` of the row is the map from the client's
/// units to the screen's, so no distance is written at 100% here (see `logical_px`).
unsafe fn place_the_caption_popup(
    pin: HWND,
    row: i32,
    width: i32,
    caption_height: i32,
) -> Option<HWND> {
    let popup = unsafe { the_caption_popup_at(pin) }?;
    let mut corner = POINT { x: 0, y: 0 };
    if !unsafe { ClientToScreen(pin, &mut corner) }.as_bool() {
        return None;
    }
    let (x, y, width, caption_height) =
        the_popup_at((corner.x, corner.y), row, width, caption_height);
    // Place and band in one call: a lowering band re-asked of a window already in it is no reorder.
    let band = the_popup_band(pin_always_on_top());
    let _ = unsafe { SetWindowPos(popup, band, x, y, width, caption_height, SWP_NOACTIVATE) };
    note_pin_trace!(
        "caption popup: placed {:#x} at {},{}+{}x{} topmost {}",
        popup.0 as isize,
        x,
        y,
        width,
        caption_height,
        band == HWND_TOPMOST
    );
    Some(popup)
}

/// Carry the caption's popup with the pin on the pin's **own motion** — `WM_MOVE` and
/// `WM_WINDOWPOSCHANGED` in the pin window's procedure — because a move repaints nothing and no paint
/// road would re-place it; a pin that maximizes, restores, is minimized or goes off the screen answers
/// here too (see `place_the_chrome_strips` for the paint road that stays).
///
/// Gated: a pin that is not on the popup road, or whose popup is not standing, asks no window anything.
pub(super) unsafe fn follow_the_pin(pin: HWND) {
    // **The pin's own visibility is asked before pin's state is, and that order is the whole of it.**
    // A pin going down clears its state before its windows go (see `end_pin`), so the state below
    // answers nothing by the time the window is hidden — and a popup left waiting on a state that is
    // gone stands over the desktop as the title bar of a window that is not there: it is a window of
    // the desktop's, so no parent of it goes off the screen, and one wearing `WS_EX_TRANSPARENT`
    // takes no press, which is a caption nobody can click away. That is what a pin closed from its
    // own close button left behind, on every pin whose caption rides in a popup (see
    // `the_caption_rides_in_a_popup`): the document and the specimen.
    if !unsafe { IsWindowVisible(pin) }.as_bool() {
        hide_the_caption_popup();
        return;
    }

    let Some(state) = the_strips_state() else {
        return;
    };
    if state.pin != pin || !state.over_a_page || caption_popup().is_none() {
        return;
    }

    if !the_pin_can_show_it(
        unsafe { IsIconic(pin) }.as_bool(),
        unsafe { IsWindowVisible(pin) }.as_bool(),
    ) {
        if let Some(popup) = caption_popup() {
            note_pin_trace!(
                "caption popup: hidden {:#x} for a minimized or invisible pin",
                popup.0 as isize
            );
        }
        hide_the_caption_popup();
        return;
    }

    if state.caption_height == 0 {
        return;
    }
    place_the_caption_popup(
        pin,
        paint::the_row_a_resize_paints_the_picture_down(),
        state.width,
        state.caption_height,
    );
}

/// Make the strips with the pin's own window: children of it, layered from the moment they
/// are made (a layered child is the one thing a film's host is allowed to have over it, and it is
/// measured to work — see the module doc over `pin_film_host`), disabled, and off the screen until
/// something is carried in them.
///
/// The class is registered here the way the host's is, and its style is nothing at all: no
/// `CS_CLASSDC`, which breaks the layered calls, and no `CS_OWNDC` either, which nothing here
/// needs — a strip's surface is this app's own DIB, not a GDI device (see `ensure_layered_surface`).
///
/// Asked wherever the pin's window is taken up, and a take-up that finds them standing finds them
/// kept: they belong to the window rather than to any road, and a strip left standing carries the
/// chrome into the next take-up's band rather than leaving it without any.
///
/// Above the host, and left there: the host is placed with `SWP_NOZORDER` wherever the band
/// goes, so this is the order that sticks — until the host is made again, which puts it on top
/// and is answered by `raise_the_chrome_strips_over_the_host` (see `pin_film_host`).
pub(super) unsafe fn take_the_strips_up(parent: HWND) {
    STRIP_CLASS_REGISTERED.call_once(|| {
        let hinstance = GetModuleHandleW(None).expect("the module's own handle");
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(the_default_answer),
            hInstance: hinstance.into(),
            hbrBackground: HBRUSH(GetStockObject(NULL_BRUSH).0),
            lpszClassName: STRIP_CLASS,
            ..Default::default()
        };
        RegisterClassExW(&class);
    });

    let Ok(hinstance) = GetModuleHandleW(None) else {
        return;
    };
    let make = |name: PCWSTR| -> Option<HWND> {
        let strip = CreateWindowExW(
            WS_EX_LAYERED,
            STRIP_CLASS,
            name,
            WS_CHILD | WS_DISABLED,
            0,
            0,
            1,
            1,
            parent,
            None,
            hinstance,
            None,
        )
        .ok()?;
        // Above the host, and left there: the host is placed with `SWP_NOZORDER` wherever the band
        // goes, so this is the order that sticks — until the host is made again (see
        // `raise_the_chrome_strips_over_the_host`).
        let _ = SetWindowPos(
            strip,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        Some(strip)
    };

    // One at a time: a take-up that finds one strip standing and the other gone keeps the one,
    // and a parent a test stood in answers the make with nothing (see
    // `stand_real_pin_window_for_a_test`).
    if !caption_strip().is_some_and(|strip| unsafe { IsWindow(strip) }.as_bool()) {
        if let Some(strip) = make(w!("caption strip")) {
            CAPTION_STRIP.store(strip.0 as isize, Ordering::SeqCst);
        }
    }
    if !transport_strip().is_some_and(|strip| unsafe { IsWindow(strip) }.as_bool()) {
        if let Some(strip) = make(w!("transport strip")) {
            TRANSPORT_STRIP.store(strip.0 as isize, Ordering::SeqCst);
        }
    }
    if !volume_strip().is_some_and(|strip| unsafe { IsWindow(strip) }.as_bool()) {
        if let Some(strip) = make(w!("volume strip")) {
            VOLUME_STRIP.store(strip.0 as isize, Ordering::SeqCst);
        }
    }
    if !fps_strip().is_some_and(|strip| unsafe { IsWindow(strip) }.as_bool()) {
        if let Some(strip) = make(w!("fps strip")) {
            FPS_STRIP.store(strip.0 as isize, Ordering::SeqCst);
        }
    }
}

/// Put the strips back over the host a take-up has just made: making it puts it on top of them,
/// and the chrome stands over the film rather than under it (see `pin_film_host`).
///
/// The caption first, the transport after it, and the volume popup last — which is the order the
/// take-up made them in: the popup stands nearest the top, the transport under it, and the caption
/// under that.
pub(super) unsafe fn raise_the_chrome_strips_over_the_host() {
    for strip in [
        caption_strip(),
        transport_strip(),
        volume_strip(),
        fps_strip(),
    ]
    .into_iter()
    .flatten()
    {
        if unsafe { IsWindow(strip) }.as_bool() {
            let _ = SetWindowPos(
                strip,
                HWND_TOP,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            );
        }
    }
}

/// Take the strips down: the pin's window they are children of is going, and a strip left
/// standing would carry the last pin's chrome into the next pin's band. Windows itself destroys
/// them with their parent; what is forgotten here are the handles.
///
/// Only tests take the pin's window down — the run keeps it between pins — so only tests ask
/// for this (see `StandingFilm`).
#[cfg(test)]
pub(super) unsafe fn take_the_strips_down() {
    use windows::Win32::UI::WindowsAndMessaging::DestroyWindow;

    if let Some(strip) = caption_strip() {
        let _ = DestroyWindow(strip);
        forget_layered_surface(strip.0 as isize);
    }
    if let Some(strip) = transport_strip() {
        let _ = DestroyWindow(strip);
        forget_layered_surface(strip.0 as isize);
    }
    if let Some(volume) = volume_strip() {
        let _ = DestroyWindow(volume);
        forget_layered_surface(volume.0 as isize);
    }
    if let Some(fps) = fps_strip() {
        let _ = DestroyWindow(fps);
        forget_layered_surface(fps.0 as isize);
    }
    if let Some(popup) = caption_popup() {
        let _ = DestroyWindow(popup);
        forget_layered_surface(popup.0 as isize);
    }
    if let Some(popup) = tooltip_popup() {
        let _ = DestroyWindow(popup);
        forget_layered_surface(popup.0 as isize);
    }
    CAPTION_STRIP.store(0, Ordering::SeqCst);
    TRANSPORT_STRIP.store(0, Ordering::SeqCst);
    VOLUME_STRIP.store(0, Ordering::SeqCst);
    FPS_STRIP.store(0, Ordering::SeqCst);
    CAPTION_POPUP.store(0, Ordering::SeqCst);
    CAPTION_POPUP_OWNER.store(0, Ordering::SeqCst);
    TOOLTIP_POPUP.store(0, Ordering::SeqCst);
    TOOLTIP_POPUP_OWNER.store(0, Ordering::SeqCst);
}

/// Put the strips where the chrome is painted: the caption across the window's first rows and
/// the transport across its last (see `pinned_band_rows`, which is where those rows are read
/// from by the paint).
///
/// It is asked wherever the pin's box is placed, so the strips never stand anywhere the band is
/// not — and a strip whose rows do not exist (a pin with no caption, or none playing) is left
/// where it is, because the sync never shows it.
pub(super) unsafe fn place_the_chrome_strips() {
    let Some(state) = the_strips_state() else {
        return;
    };

    // The row a resize pushed the pin's picture down by, which is the row the window was moved up by:
    // a strip is placed in the client's own coordinates and so rides that move, and adding the row
    // here is what keeps the chrome on the box the pin's picture landed on (see
    // `the_slack_a_resize_paints_with`). The sizes are the pin's own and not the surface's, so only
    // the place moves.
    let row = paint::the_row_a_resize_paints_the_picture_down();

    // A caption that has stopped riding in the popup — another kind, another page, a pin that went —
    // is the popup taken off the screen here, before the place a child strip is put at could leave it
    // standing over a band it no longer belongs to.
    if !state.over_a_page {
        hide_the_caption_popup();
    }

    // A caption over a page the Shell composes into the pin rides in a popup of its own, and the child
    // strip is not placed for it at all: it is hidden in `sync_the_chrome_strips` too, so the chrome is
    // never drawn twice (see `the_strips_state`).
    if state.caption_height > 0 {
        if state.over_a_page {
            place_the_caption_popup(state.pin, row, state.width, state.caption_height);
        } else if let Some(strip) = caption_strip() {
            let _ = SetWindowPos(
                strip,
                HWND::default(),
                0,
                row,
                state.width,
                state.caption_height,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
    }

    if state.transport_height > 0 {
        if let Some(strip) = transport_strip() {
            let _ = SetWindowPos(
                strip,
                HWND::default(),
                0,
                state.height - state.transport_height + row,
                state.width,
                state.transport_height,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
    }

    if let Some(volume) = state.volume {
        if let Some(strip) = volume_strip() {
            let _ = SetWindowPos(
                strip,
                HWND::default(),
                volume.left,
                volume.top + row,
                (volume.right - volume.left).max(1),
                (volume.bottom - volume.top).max(1),
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
    }

    if let Some(fps) = state.fps {
        if let Some(strip) = fps_strip() {
            let _ = SetWindowPos(
                strip,
                HWND::default(),
                fps.left,
                fps.top + row,
                (fps.right - fps.left).max(1),
                (fps.bottom - fps.top).max(1),
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
    }
}

/// Carry the strip's pixels into its own layered surface, and answer whether they were carried.
///
/// The surface asked for is the strip's own, kept between paints like every other layered surface
/// (see `ensure_layered_surface`). The pixels are copied verbatim from the surface the chrome was
/// painted on — they are already the form a layered window is composited from (see `pin_chrome`).
unsafe fn paint_a_strip(strip: HWND, surface: &DibSurface) -> bool {
    let (width, height) = (surface.width, surface.height);
    if width == 0 || height == 0 {
        return false;
    }

    let Some(bits) = ensure_layered_surface(strip.0 as isize, width, height) else {
        return false;
    };
    unsafe {
        std::ptr::copy_nonoverlapping(surface.bits(), bits, width as usize * height as usize * 4);
    }

    let Some(mem_dc) = layered_surface_dc(strip.0 as isize) else {
        return false;
    };
    let src_point = POINT { x: 0, y: 0 };
    let size = SIZE {
        cx: width as i32,
        cy: height as i32,
    };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };
    // The place is not given: the strip stands where `place_the_chrome_strips` put it, and
    // `UpdateLayeredWindow` with no place changes the pixels and the size and nothing else.
    unsafe {
        UpdateLayeredWindow(
            strip,
            None,
            None,
            Some(&size),
            mem_dc,
            Some(&src_point),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        )
        .is_ok()
    }
}

/// Show or hide one strip as the chrome and the host ask, carrying its pixels up first so that a
/// strip is never on the screen without what belongs in it.
///
/// A strip whose pixels cannot be carried — the surface the chrome was painted on is not the size
/// of the strip's rows now, which is a box the paint has not caught up with yet — is kept off the
/// screen rather than shown carrying what it last had: the paint that follows the box change
/// repaints it and the sync after that paint shows it (see `sync_the_chrome_strips`).
unsafe fn set_the_strip_at(
    strip: HWND,
    surface: Option<&DibSurface>,
    wanted: (u32, u32),
    shown: bool,
    trace_as: Option<&str>,
) {
    // The strip's own bit, not `IsWindowVisible`: that answer is false under a hidden pin, and a
    // strip left up by one pin would otherwise be revealed with the next (see `show_pinned_window`).
    let up = unsafe { GetWindowLongPtrW(strip, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
    if !shown {
        if up {
            let _ = unsafe { ShowWindow(strip, SW_HIDE) };
            if let Some(name) = trace_as {
                note_pin_trace!("{name}: hidden {:#x}", strip.0 as isize);
            }
        }
        return;
    }

    let carries = surface
        .map(|surface| (surface.width, surface.height) == wanted)
        .unwrap_or(false);
    if carries && unsafe { paint_a_strip(strip, surface.expect("the surface the strip carries")) } {
        if !up {
            let _ = unsafe { ShowWindow(strip, SW_SHOWNOACTIVATE) };
            if let Some(name) = trace_as {
                note_pin_trace!(
                    "{name}: shown {:#x} {}x{}",
                    strip.0 as isize,
                    wanted.0,
                    wanted.1
                );
            }
        }
    } else if up {
        let _ = unsafe { ShowWindow(strip, SW_HIDE) };
        if let Some(name) = trace_as {
            note_pin_trace!("{name}: hidden {:#x}", strip.0 as isize);
        }
    }
}

/// Bring the strips in line with the pin and its chrome, which is the one applier every road
/// answers: the tick's chrome-change branch, the paint the chrome's own show and hide are answered
/// on, and wherever the host's own visibility changes (see `set_the_pin_film_host_visible`, whose
/// show and hide are every road a park, a swap and the film's own arrival take). A strip is on the
/// screen while the chrome asks for it, and what it carries is the pixels the pin painted into
/// those strips the last time it painted — the pin's bitmap carries none of them (see
/// `render_pinned_preview_at`).
///
/// The place is put first: a box the paint has not caught up with yet is a size the strips'
/// surfaces do not have, and a strip shown carrying what it last had is kept off the screen until
/// the paint after the box change repaints it (see `set_the_strip_at`).
pub(super) unsafe fn sync_the_chrome_strips() {
    // The persistent `Info Panel` of Pin Mode follows the pin on every road its chrome is synced,
    // including a painted update that has just changed the file the pin is showing.
    pin_info_panel::sync();
    // The strips stand where the chrome is painted before anything is carried into them, so a
    // resize answers them on the paint it is painted on rather than on the place after it.
    place_the_chrome_strips();

    let Some(state) = the_strips_state() else {
        // No pin to read, or a pin collapsed into its bubble: whatever the strips are carrying,
        // nothing on screen is asking for any of it.
        for strip in [
            caption_strip(),
            transport_strip(),
            volume_strip(),
            caption_popup(),
            tooltip_popup(),
        ]
        .into_iter()
        .flatten()
        {
            let _ = unsafe { ShowWindow(strip, SW_HIDE) };
        }
        return;
    };

    // The caption over a page the Shell composes into the pin is carried by the popup, and the child
    // strip is kept off the screen there so the chrome is never drawn twice (see `the_strips_state`).
    let (Some(transport), Some(volume)) = (transport_strip(), volume_strip()) else {
        return;
    };
    let Some(fps) = fps_strip() else {
        return;
    };
    let carrying_the_popup = state.over_a_page;
    let caption = if carrying_the_popup {
        if let Some(child) = caption_strip() {
            let _ = unsafe { ShowWindow(child, SW_HIDE) };
        }
        unsafe { the_caption_popup_at(state.pin) }
    } else {
        hide_the_caption_popup();
        caption_strip()
    };
    let Some(caption) = caption else {
        return;
    };

    let caption_wanted = (
        state.width.max(1) as u32,
        state.caption_height.max(1) as u32,
    );
    CHROME_SURFACE.with(|cell| {
        let surface = cell.borrow();
        unsafe {
            set_the_strip_at(
                caption,
                surface.as_ref(),
                caption_wanted,
                state.caption,
                carrying_the_popup.then_some("caption popup"),
            );
        }
    });

    let transport_wanted = (
        state.width.max(1) as u32,
        state.transport_height.max(1) as u32,
    );
    TRANSPORT_SURFACE.with(|cell| {
        let surface = cell.borrow();
        unsafe {
            set_the_strip_at(
                transport,
                surface.as_ref(),
                transport_wanted,
                state.bar,
                None,
            );
        }
    });

    let volume_wanted = state
        .volume
        .map(|rect| {
            (
                (rect.right - rect.left).max(1) as u32,
                (rect.bottom - rect.top).max(1) as u32,
            )
        })
        .unwrap_or((1, 1));
    VOLUME_SURFACE.with(|cell| {
        let surface = cell.borrow();
        unsafe {
            set_the_strip_at(
                volume,
                surface.as_ref(),
                volume_wanted,
                state.volume.is_some(),
                None,
            );
        }
    });

    let fps_wanted = state
        .fps
        .map(|rect| {
            (
                (rect.right - rect.left).max(1) as u32,
                (rect.bottom - rect.top).max(1) as u32,
            )
        })
        .unwrap_or((1, 1));
    FPS_SURFACE.with(|cell| {
        let surface = cell.borrow();
        unsafe {
            set_the_strip_at(fps, surface.as_ref(), fps_wanted, state.fps.is_some(), None);
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    /// **The popup road is the browser's two picture kinds and nothing else**: every other kind — and
    /// the same two where the page runs and stands in front of the pin as a window of the user's —
    /// keeps the child strip it always had (see `the_caption_rides_in_a_popup`).
    #[test]
    fn only_a_page_the_pin_draws_carries_its_caption_in_a_popup() {
        for kind in [Some(MediaType::EngineSvg), Some(MediaType::EngineFont)] {
            assert!(the_caption_rides_in_a_popup(true, true, kind), "{kind:?}");
            assert!(
                !the_caption_rides_in_a_popup(false, false, kind),
                "{kind:?} that runs keeps its child strip"
            );
        }

        for kind in [
            Some(MediaType::StaticImage),
            Some(MediaType::Text),
            Some(MediaType::Archive),
            Some(MediaType::NativeVideo),
            Some(MediaType::Video),
            Some(MediaType::Audio),
            None,
        ] {
            assert!(!the_caption_rides_in_a_popup(true, true, kind), "{kind:?}");
        }
    }

    /// A caption tooltip over a document viewer stands above the caption button while the work
    /// area has room, and goes horizontally beside the button — clear of the mouse cursor — when
    /// the pin is moved to the top edge of its display and there is no room above.
    #[test]
    fn a_tooltip_over_a_document_viewer_stands_above_it_or_horizontally_beside_it() {
        let work = ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        let panel = (160, 23);

        // Room above the button: the panel stands above the pin's window, centred on the button.
        let anchor = RECT {
            left: 900,
            top: 500,
            right: 946,
            bottom: 530,
        };
        let (x, y) = place_the_tooltip(anchor, panel, work, Some((923, 515)), 96);
        assert_eq!(y, 500 - 6 - 23, "the panel hangs above the button");
        assert_eq!(x, (900 + 946 - 160) / 2, "and is centred on it");

        // A pin at the top edge of the work area has no room above: the panel is moved
        // horizontally beside the button instead, staying inside the work area and away from the
        // cursor in the button.
        let at_top = RECT {
            left: 900,
            top: 0,
            right: 946,
            bottom: 30,
        };
        let (x, y) = place_the_tooltip(at_top, panel, work, Some((923, 15)), 96);
        assert_eq!(x, 900 - 6 - 160, "the panel stands left of the button");
        assert_eq!(
            y, 4,
            "centred in the caption row and kept off the work area edge"
        );
        assert!(
            !(923 >= x && 923 < x + 160 && 15 >= y && 15 < y + 23),
            "the panel does not cover the cursor at ({x}, {y})"
        );

        // A button against the left edge has no room on its left, so the panel takes the right.
        let at_left = RECT {
            left: 0,
            top: 0,
            right: 46,
            bottom: 30,
        };
        let (x, y) = place_the_tooltip(at_left, panel, work, Some((23, 15)), 96);
        assert_eq!(x, 46 + 6, "the panel stands right of the button");
        assert_eq!(y, 4);
        assert!(
            !(23 >= x && 23 < x + 160 && 15 >= y && 15 < y + 23),
            "and clear of the cursor"
        );

        // A work area too narrow to fit the panel on either side of the button shifts it off the
        // cursor vertically rather than letting it cover the pointer.
        let narrow = ScreenBounds {
            left: 0,
            top: 0,
            right: 200,
            bottom: 120,
        };
        let middle = RECT {
            left: 77,
            top: 0,
            right: 123,
            bottom: 30,
        };
        let (x, y) = place_the_tooltip(middle, (180, 23), narrow, Some((100, 15)), 96);
        assert!(
            !(100 >= x && 100 < x + 180 && 15 >= y && 15 < y + 23),
            "the clamped panel at ({x}, {y}) still does not cover the cursor"
        );
    }

    /// A text tooltip hangs below its caption row, centred on the run it describes, may be wider
    /// than the pin window, moves above the strip where the work area has no room below it, and
    /// stays inside the display's work area.
    #[test]
    fn a_text_tooltip_hangs_below_the_caption_and_may_be_wider_than_the_pin() {
        let work = ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        let panel = (600, 23);
        let anchor = RECT {
            left: 800,
            top: 100,
            right: 900,
            bottom: 130,
        };
        let (x, y) = place_the_text_tooltip(anchor, panel, work, Some((850, 115)), 96);
        assert_eq!(y, 130 + 6, "the panel hangs below the caption row");
        assert_eq!(
            x,
            (800 + 900 - 600) / 2,
            "and is centred on the run it describes"
        );
        assert!(
            x < 0 || x + panel.0 > 400,
            "a wide panel is not held to a pin box"
        );

        let near_bottom = RECT {
            left: 800,
            top: 1040,
            right: 900,
            bottom: 1070,
        };
        let (_, y) = place_the_text_tooltip(near_bottom, panel, work, Some((850, 1055)), 96);
        assert_eq!(
            y,
            1040 - 6 - 23,
            "with no room below it moves above the strip"
        );

        let edge = RECT {
            left: 0,
            top: 100,
            right: 40,
            bottom: 130,
        };
        let (x, _) = place_the_text_tooltip(edge, panel, work, Some((20, 115)), 96);
        assert_eq!(
            x, 4,
            "a panel wider than the room left is held inside the work area"
        );
    }

    /// The tooltip popup carries the panel's own pixels at the placed box, is owned by the pin,
    /// sits in the pin's own band, and goes away when hidden.
    #[test]
    fn the_tooltip_popup_carries_its_panel_and_hides_again() {
        use super::super::tests::{
            a_window_of_the_suite, put_away_a_window_of_the_suite, the_room_to_itself,
        };
        use windows::Win32::UI::WindowsAndMessaging::{
            GetWindowLongPtrW, GetWindowRect, GWLP_HWNDPARENT, WINDOW_EX_STYLE,
        };

        let _room = the_room_to_itself();
        let pin = unsafe {
            a_window_of_the_suite(
                WINDOW_EX_STYLE::default(),
                w!("STATIC"),
                WS_POPUP,
                (40, 40, 360, 220),
            )
        };

        // The strip class the popup is made from is registered with the pin's chrome strips.
        unsafe { take_the_strips_up(pin) };

        // One part in 255 so the test's popup is on the desktop and drawn as nothing.
        let pixels: Vec<u8> = [0u8, 0, 0, 1].repeat(40 * 12);
        let shown = unsafe { show_the_tooltip(pin, &pixels, 40, 12, (100, 100), true) };
        assert!(shown, "the popup window was made and carried the panel");

        let popup = tooltip_popup().expect("a tooltip popup was made");
        assert!(unsafe { IsWindowVisible(popup) }.as_bool());
        assert_eq!(
            unsafe { GetWindowLongPtrW(popup, GWLP_HWNDPARENT) },
            pin.0 as isize,
            "the popup is owned by the pin's window"
        );
        let mut rect = RECT::default();
        unsafe { GetWindowRect(popup, &mut rect) }.expect("the popup's box");
        assert_eq!((rect.left, rect.top), (100, 100));
        assert_eq!((rect.right - rect.left, rect.bottom - rect.top), (40, 12));
        let (carried, width, height) = layered_surface_pixels(popup.0 as isize).expect("a surface");
        assert_eq!((width, height), (40, 12));
        assert_eq!(
            &carried[..4],
            &[0, 0, 0, 1],
            "the panel's pixels were carried"
        );

        hide_the_tooltip_popup();
        assert!(!unsafe { IsWindowVisible(popup) }.as_bool());
        unsafe {
            take_the_strips_down();
        }
        assert!(
            layered_surface_pixels(popup.0 as isize).is_none(),
            "the popup's surface is forgotten with the window it belonged to"
        );
        unsafe {
            put_away_a_window_of_the_suite(pin);
        }
    }

    /// The popup stands at the pin's caption rows in screen coordinates: the client's corner plus the
    /// row a resize carries the picture down by, its own width and the caption's height, and never a
    /// box of no rows (see `place_the_caption_popup`).
    #[test]
    fn the_caption_popup_stands_at_the_pins_caption_rows() {
        assert_eq!(the_popup_at((500, 400), 0, 640, 28), (500, 400, 640, 28));
        assert_eq!(
            the_popup_at((500, 400), 3, 640, 28),
            (500, 403, 640, 28),
            "a resize's row moves the caption and not the client"
        );
        assert_eq!(
            the_popup_at((0, 0), 0, 0, 0),
            (0, 0, 1, 1),
            "a window never a box of none"
        );
    }
}
