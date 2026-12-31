//! Windows that carry the pin's chrome and overlay pixels above whatever composites in the pin's
//! band (a hosted film, the DWM page thumbnail, a cover, or the pin's own picture).
//!
//! WHY: the pin's layered bitmap paints no chrome pixels — only the alpha-1 hit-test claim on
//! chrome rows (`paint.rs::render_pinned_preview_at`, `chrome_rows_are_hit_testable`). Chrome is
//! painted into TLS DIB surfaces (`CHROME_SURFACE`, `TRANSPORT_SURFACE`, `VOLUME_SURFACE`,
//! `FPS_SURFACE`) and copied by `UpdateLayeredWindow` into layered child strips of the real pin
//! window: caption (first rows), transport (last rows), volume popup footprint, FPS popup footprint.
//! A DWM thumbnail composites over the pin window's own content, so chrome painted into the pin's
//! bitmap would sit under it; a film host stands behind the pin's layered bitmap
//! (`pin_film_host::place_pair_in_band_atomic`), and `own_the_pin_window` keeps the chrome above
//! the host it owns while the strips are re-raised over it
//! (`raise_the_chrome_strips_over_the_host`).
//!
//! Tooltip popup: over Full Mode's Chromium viewer (`Pdf` full document) the viewer covers the pin's
//! band below the caption, so text/document-viewer tooltips ride in a separate owned layered popup
//! carrying the panel's own pixels (`the_tooltip_popup_at`, `show_the_tooltip`, `place_the_tooltip`,
//! `place_the_text_tooltip`).
//!
//! Input: strip children are `WS_DISABLED`, so `WindowFromPoint` skips them and presses land on the
//! pin (answered by its coordinates). The film host keeps presses through `WM_NCHITTEST`
//! `HTTRANSPARENT` instead (see `pin_film_host`). Popups are top-level: a disabled top-level popup
//! is NOT skipped by `WindowFromPoint` (measured), so they also wear `WS_EX_TRANSPARENT` plus
//! `WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` (`the_caption_popup_at`,
//! `the_tooltip_popup_at`).
//!
//! GOTCHA: every layered window here uses per-pixel `UpdateLayeredWindow` and never
//! `SetLayeredWindowAttributes`: once SLWA is called on a layered window, ULW fails on it until the
//! layered bit is cleared and re-set (measured, like the layered-child pair itself).
//!
//! Lifecycle: strips are created with the real pin window (`pin_real_window.rs::real_pin_window_at`
//! -> `take_the_strips_up`), belong to that window regardless of media kind/host, and are placed and
//! shown/hidden by `place_the_chrome_strips` / `sync_the_chrome_strips`.

use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::Graphics::Gdi::{GdiFlush, GetStockObject, HBRUSH, NULL_BRUSH};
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

/// Window class shared by the four strips and both popups: default proc, no own drawing/input;
/// pixels come only from `UpdateLayeredWindow` (see module doc). Distinct from the pin window's
/// class for the same reason the film host has its own (`pin_film_host.rs::FILM_HOST_CLASS`).
const STRIP_CLASS: PCWSTR = w!("RustHoverPreviewPinChromeStrip");

/// `DefWindowProcW` shim for `WNDCLASSEXW::lpfnWndProc`: default handling only (window draws
/// nothing, takes nothing; pixels are `UpdateLayeredWindow`, see module doc).
unsafe extern "system" fn the_default_answer(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

// Child-strip window handles (`0` = not made): set by `take_the_strips_up` with the real pin
// window, cleared by `take_the_strips_down`, read via the `*_strip()` accessors.
static CAPTION_STRIP: AtomicIsize = AtomicIsize::new(0);
static TRANSPORT_STRIP: AtomicIsize = AtomicIsize::new(0);
static VOLUME_STRIP: AtomicIsize = AtomicIsize::new(0);
/// Handle of the FPS-popup strip (`0` = none); same lifecycle as `CAPTION_STRIP`. Needed for the
/// volume panel's reason: the pace panel floats over whatever draws the picture, and a panel painted
/// into the pin's own surface would be under a hosted film.
static FPS_STRIP: AtomicIsize = AtomicIsize::new(0);
static STRIP_CLASS_REGISTERED: Once = Once::new();

/// Caption popup handle (`0` = none) and its owner pin window handle (`CAPTION_POPUP_OWNER`); made
/// lazily by `the_caption_popup_at` for pins whose caption rides in a popup
/// (`the_caption_rides_in_a_popup`).
static CAPTION_POPUP: AtomicIsize = AtomicIsize::new(0);
static CAPTION_POPUP_OWNER: AtomicIsize = AtomicIsize::new(0);

/// Tooltip popup handle (`0` = none) and its owner pin window handle (`TOOLTIP_POPUP_OWNER`); made
/// lazily by `the_tooltip_popup_at`.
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

/// Snapshot of the pin state one strip place/sync reads (`the_strips_state`): pin window, box,
/// caption/transport heights, whether each chrome piece is painted now, popup footprints, and
/// whether the caption rides in the popup. Same read as `paint.rs::pinned_paint`, so strips are
/// placed/sized exactly where the chrome was painted; `the_strips_state` returns `None` with no pin
/// or a collapsed pin.
struct TheStripsState {
    /// The real pin window (`pin_real_window::real_pin_window()`) the strips belong to and the caption
    /// popup is owned by/placed against.
    pin: HWND,
    width: i32,
    height: i32,
    caption_height: i32,
    transport_height: i32,
    caption: bool,
    bar: bool,
    /// Volume popup paint footprint (`pin_chrome::volume_popup_bounds`), `None` while closed.
    volume: Option<RECT>,
    /// FPS popup paint footprint, `None` while closed (see `PinFps`).
    fps: Option<RECT>,
    /// Whether the caption rides in the owned popup instead of the child strip
    /// (`the_caption_rides_in_a_popup`).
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

    // WHY over_a_page: a non-running `EngineSvg`/`EngineFont` page is drawn by the Shell as a DWM
    // thumbnail over the pin (`pin_page_thumbnail`), over the pin's own content *and* child windows,
    // so a caption in a child strip would sit under the page while its buttons still took presses.
    // A running page is a user window in front of the pin, so the child strip is right. Both flags
    // come from `pin_overlay_chrome` (identical via `pin_hides_chrome`).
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

/// Caption popup owned by `pin`, created lazily and reused; a kept popup that is gone or owned by
/// another pin is destroyed (surface forgotten) and remade from `STRIP_CLASS` with
/// `WS_POPUP | WS_DISABLED` and `WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT`.
///
/// GOTCHA: `WS_EX_TRANSPARENT` is what lets presses fall through to the pin: a disabled top-level
/// popup is NOT skipped by `WindowFromPoint` (measured: a disabled `WS_POPUP` ate every press),
/// while a layered `WS_EX_TRANSPARENT` window is ignored by hit testing; `WS_DISABLED` and
/// `WS_EX_NOACTIVATE` stay so it takes no keyboard and no focus.
///
/// Ownership: `GWLP_HWNDPARENT = pin` keeps it over its owner without raising. An owned window does
/// not inherit its owner's topmost band, so `place_the_caption_popup` mirrors the pin's band via
/// `the_popup_band(pin_always_on_top())`; never `HWND_TOP`.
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

/// Hide the caption popup if its own `WS_VISIBLE` bit is set (window and handles kept for reuse).
/// Called when the caption stops riding in the popup, the pin is not visible/minimized, or the pin
/// is going down: unlike child strips this owned top-level window is not hidden with its owner
/// (`pin_bubble.rs::hide_pinned_windows` hides it explicitly).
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

/// Tooltip popup owned by `pin` (`IsWindow(pin)` checked first), created lazily and reused; remade
/// from `STRIP_CLASS` with `WS_POPUP | WS_DISABLED`, `WS_EX_LAYERED | WS_EX_NOACTIVATE`,
/// `WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT`, and `GWLP_HWNDPARENT` set to `pin`.
///
/// WHY its own pixels/popup: over a Full Mode document Chromium's viewer covers the pin's band
/// below the caption, so an in-surface tooltip is under the viewer and unreadable; the popup
/// carries the tooltip panel's own pixels (`show_the_tooltip`, called from
/// `paint.rs::paint_pin_tooltip_in_a_popup`), takes no input and leaves pin/viewer z-order alone.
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

/// Move a tooltip box off the cursor when it would cover it: left/right of the cursor first (only
/// when `cursor_y` is inside the box's rows), then above/below, else clamp to `limits`.
/// UNIT: physical px screen coordinates; `limits` = `(min_x, min_y, max_x, max_y)` for the box's
/// top-left; cover test is inclusive top-left, exclusive bottom-right. GOTCHA: when the work area
/// is smaller than the box, the clamped fallback may still cover the cursor.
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

/// Place a document-viewer caption tooltip in screen coordinates: above the anchor button (so
/// above the pin window, clear of the viewer below the caption) when `anchor.top - gap - height` is
/// at least `min_y`, horizontally centred and clamped; else beside the anchor (vertically
/// centred/clamped, preferring the side with more room, else the side that fits, else centred
/// clamp). Then `clear_of_cursor`.
/// UNIT: physical px; `work` is the monitor work area; inset `edge = logical_px(dpi, 4.0)`;
/// `gap = pin_chrome::tooltip_gap(dpi)` (6 px at 96 dpi); `size` includes shadow.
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

/// Place a text tooltip (caption filename/detail run) in screen coordinates: below the anchor
/// (`anchor.bottom + gap`) if `<= max_y`, else above (`anchor.top - gap - height`) if `>= min_y`,
/// else clamped; horizontally centred on the run and clamped to the work area; then
/// `clear_of_cursor`.
/// UNIT: physical px; the panel is the whole wording's size (may exceed the pin window, like a
/// menu panel held to the display rather than the window); `edge = logical_px(dpi, 4.0)`;
/// `gap = pin_chrome::tooltip_gap(dpi)`.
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

/// Copy `pixels` (`width * height * 4` bytes, premultiplied BGRA) into the pin's tooltip popup's
/// layered surface and show it at `at` in the popup's band (`the_popup_band(always_on_top)`).
/// Returns `false` on bad size/short pixels, missing popup/surface/DC, or `UpdateLayeredWindow`
/// failure, so the caller keeps its in-surface tooltip as fallback.
/// UNIT: `at` is screen px; `width`/`height` physical px.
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

/// Hide the tooltip popup if its own `WS_VISIBLE` bit is set; window and handles kept for reuse.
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

/// True only when the caption must ride in `the_caption_popup_at` rather than the child strip:
/// `overlay && hides_chrome && kind in {EngineSvg, EngineFont}` (both flags come from
/// `pin_overlay_chrome`). A running page (`page_runs`) yields false flags -> child strip (the page
/// window stands in front of the pin); any other kind or `None` -> false.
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

/// Caption popup box `(x, y, width, height)` in screen px from the pin's client `origin`:
/// `origin.0`, `origin.1 + row`, width/caption height floored at 1 (`place_the_caption_popup`).
/// UNIT: `origin` is `ClientToScreen(pin, 0, 0)`; `row` and `caption_height` are client px.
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

/// Z-order band for both owned popups (`place_the_caption_popup`, `show_the_tooltip`):
/// `HWND_TOPMOST` when always-on-top is on, else `HWND_NOTOPMOST`. Never `HWND_TOP`: an owned
/// window does not inherit its owner's topmost band, and raising to top would cover other apps.
pub(super) fn the_popup_band(always_on_top: bool) -> HWND {
    if always_on_top {
        HWND_TOPMOST
    } else {
        HWND_NOTOPMOST
    }
}

/// Whether the pin window can show its popup: `!minimized && visible` (`follow_the_pin`).
pub(super) fn the_pin_can_show_it(minimized: bool, visible: bool) -> bool {
    !minimized && visible
}

/// Place the caption popup at the pin's caption rows in screen coordinates and its band
/// (`the_popup_band(pin_always_on_top())`) in one `SetWindowPos`; returns the popup, or `None` if
/// popup creation or `ClientToScreen` fails. `row` is the client-px resize row
/// (`paint.rs::the_row_a_resize_paints_the_picture_down`); being a top-level owned window, the popup
/// travels with the pin on every placement, like the child strip.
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
    // Place and band in one call: re-asking a lowering band of a window already in it does not reorder.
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

/// Move/hide the caption popup on the pin's own motion (`window_proc.rs` `WM_MOVE` and
/// `WM_WINDOWPOSCHANGED` arm): a move repaints nothing, so no paint road would re-place it; this also
/// covers maximize/restore/minimize/off-screen (the paint road stays `place_the_chrome_strips`).
///
/// ORDER: `IsWindowVisible(pin)` first -> `hide_the_caption_popup`; then gate on `the_strips_state()`
/// matching `pin`, `over_a_page`, and a standing caption popup (else return, no further window
/// calls); hidden if iconic/invisible; then place at the resize row unless `caption_height == 0`.
pub(super) unsafe fn follow_the_pin(pin: HWND) {
    // GOTCHA: pin visibility is asked before pin state, and the order is load-bearing: end_pin clears
    // PIN_STATE before the window is hidden (`pin_window::end_pin` ->
    // `pin_lifecycle::end_pin_state`), so once the state is gone `the_strips_state()` is None and this
    // would return with the popup still up. A `WS_EX_TRANSPARENT` top-level owned popup left behind
    // takes no press, so the caption could never be clicked away.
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

/// Register `STRIP_CLASS` once (style zero: no `CS_CLASSDC` — breaks the layered ULW calls — and no
/// `CS_OWNDC`, since strips use their own DIB surfaces, not a GDI device; see
/// `surfaces.rs::ensure_layered_surface`) and make/keep the four child strips (`WS_EX_LAYERED`,
/// `WS_CHILD | WS_DISABLED`, 1x1, hidden, parent `parent`): caption, transport, volume, FPS. Called
/// on real pin window create and reuse paths (`pin_real_window.rs::real_pin_window_at`) and tests.
///
/// INVARIANT: each slot is remade only when its handle is not a live window (`IsWindow`), so a
/// take-up that finds one strip standing and another gone keeps the standing one; a failed
/// `CreateWindowExW` (e.g. invalid parent) skips just that strip.
///
/// Z-order: each new strip is raised with `HWND_TOP`; the film host is placed with `SWP_NOZORDER`
/// wherever its band goes, so strips stay above it until the host is remade ->
/// `raise_the_chrome_strips_over_the_host` (`pin_film_host.rs`).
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
        // Raise over any standing film host; host placements use SWP_NOZORDER, so this sticks until
        // the host is remade (`raise_the_chrome_strips_over_the_host`).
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

    // Each slot checked independently: keep a live strip, remake a dead or missing one.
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

/// Re-assert the strips above a film host that `pin_film_host.rs` just created or promoted
/// (`create`, hover->pin promotion): making the host puts it on top of the strips. Each live strip
/// is raised with `HWND_TOP` in array order caption -> transport -> volume -> fps, so later entries
/// end above earlier ones (fps on top, then volume, transport, caption).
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

/// Test-only: destroy the four strips and both popups, forget each layered surface, clear all eight
/// handle slots. Production keeps the real pin window between pins (`hide_real_pin_window`), except
/// `destroy_real_pin_window` (Full Mode exit) where Windows destroys child strips/owned popups and
/// stale slots are rebuilt by `take_the_strips_up` / `the_caption_popup_at` / `the_tooltip_popup_at`
/// on `IsWindow` checks. Callers: `src/ui/preview_window/tests/pin_film_host_window.rs::StandingFilm`,
/// `src/ui/preview_window/tests/pin_page_raised.rs::the_window_and_the_registration_are_owed_the_page_rather_than_the_wait`,
/// and this module's `the_tooltip_popup_carries_its_panel_and_hides_again` test.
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

/// Place the child strips (and the caption popup when `over_a_page`) at the chrome's paint geometry
/// in client px; sizes come from the pin state, not from the painted surfaces. Does not show/hide
/// strips (`sync_the_chrome_strips` does); only hides the caption popup when `!over_a_page`. Caption
/// only when `caption_height > 0` (popup via `place_the_caption_popup`, else child strip); transport
/// only when `transport_height > 0` at `height - transport_height + row`; volume/fps footprints at
/// bounds + row; all `SWP_NOZORDER | SWP_NOACTIVATE`.
pub(super) unsafe fn place_the_chrome_strips() {
    let Some(state) = the_strips_state() else {
        return;
    };

    // Resize slack row: the paint pushes the picture down by `row` and moves the window up by it;
    // strips are positioned in client coordinates and ride the window move, so adding `row` keeps
    // the chrome on the box the picture landed on (`paint.rs::the_slack_a_resize_paints_with`).
    let row = paint::the_row_a_resize_paints_the_picture_down();

    // Off the popup road (another kind/page, or no pin): hide the popup before placing the child
    // strip so it cannot remain over a band it no longer belongs to.
    if !state.over_a_page {
        hide_the_caption_popup();
    }

    // Over a composed page the caption rides in the popup; the child strip is not placed here and is
    // hidden in `sync_the_chrome_strips`, so the chrome is never drawn twice.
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

/// Copy `surface`'s premultiplied BGRA pixels verbatim into the strip's own layered surface
/// (`surfaces.rs::ensure_layered_surface`, kept between paints) and push them with
/// `UpdateLayeredWindow(ULW_ALPHA, AC_SRC_OVER, AC_SRC_ALPHA, alpha 255)`. Returns `false` on zero
/// size, missing surface/DC, or ULW failure. `surface` was painted by `pin_chrome` into
/// `CHROME_SURFACE`/`TRANSPORT_SURFACE`/`VOLUME_SURFACE`/`FPS_SURFACE`.
unsafe fn paint_a_strip(strip: HWND, surface: &DibSurface) -> bool {
    let (width, height) = (surface.width, surface.height);
    if width == 0 || height == 0 {
        return false;
    }

    let Some(bits) = ensure_layered_surface(strip.0 as isize, width, height) else {
        return false;
    };
    // ORDER: commit the batch `paint_caption`/`paint_transport` drew into `surface` before the
    // non-GDI copy of its bits.
    let _ = unsafe { GdiFlush() };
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
    // No dst point: position comes from `place_the_chrome_strips`; ULW with `pptDst` None changes
    // only pixels and size.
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

/// Show or hide one strip: when `shown`, carry `surface` pixels first and show only when the
/// surface matches `wanted` size and `paint_a_strip` succeeds; on any mismatch/failure hide the
/// strip rather than show stale pixels (the paint after the box change repaints and re-syncs).
/// When `!shown`, hide it. `trace_as` names the strip in `note_pin_trace!` lines.
unsafe fn set_the_strip_at(
    strip: HWND,
    surface: Option<&DibSurface>,
    wanted: (u32, u32),
    shown: bool,
    trace_as: Option<&str>,
) {
    // Own WS_VISIBLE bit, not `IsWindowVisible` (false under a hidden parent pin): a strip left up by
    // a previous pin would otherwise be revealed with the next (`pin_lifecycle.rs::show_pinned_window`).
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

/// Bring Info Panel, strip placement, visibility and pixels in line with the pin and chrome state.
/// Callers: tick chrome-change branch (`event_loop.rs` `refresh_pin_chrome` true), every pin paint
/// (`paint.rs::render_pinned_preview_at`), and film host visibility roads
/// (`pin_film_host.rs::set_the_pin_film_host_visible`). A strip is on screen while chrome state asks
/// for it and carries the pixels the pin painted into the TLS surfaces — the pin's bitmap carries
/// none (`paint.rs::render_pinned_preview_at`).
///
/// ORDER: `pin_info_panel::sync()` -> `place_the_chrome_strips()` (place before carrying pixels, so a
/// box the paint has not caught up with matches no surface size and the strip stays hidden until the
/// next paint) -> read `the_strips_state()`.
/// GOTCHA: the later `let (Some(transport), Some(volume))` / `let Some(fps)` early returns skip
/// caption sync entirely when any strip handle is missing.
pub(super) unsafe fn sync_the_chrome_strips() {
    // Persistent Pin Mode Info Panel follows every chrome sync, including painted updates that just
    // changed the file the pin shows (`pin_info_panel::sync`).
    pin_info_panel::sync();
    // Place before carrying pixels: a resize is answered on the paint it is painted on, not after.
    place_the_chrome_strips();

    let Some(state) = the_strips_state() else {
        // No pin or collapsed into bubble: hide caption/transport/volume/fps strips and both popups
        // (`fps_strip()` is in this list: a visible pace strip must not outlive the pin/collapse).
        for strip in [
            caption_strip(),
            transport_strip(),
            volume_strip(),
            fps_strip(),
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

    // Over a composed page the caption is carried by the popup; hide the child strip so the chrome is
    // never drawn twice.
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

    /// `the_caption_rides_in_a_popup`: true only for `EngineSvg`/`EngineFont` with both `overlay` and
    /// `hides_chrome` true; false when both flags are false and false for every other kind and `None`.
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

    /// `place_the_tooltip` at 96 dpi: above the anchor when the work area has room, else beside it
    /// (left/right whichever fits or has more room), clamped to the work area and clear of the cursor
    /// (`clear_of_cursor`), including a work area too narrow for either side.
    #[test]
    fn a_tooltip_over_a_document_viewer_stands_above_it_or_horizontally_beside_it() {
        let work = ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        let panel = (160, 23);

        // Room above: panel above the pin window, centred on the button.
        let anchor = RECT {
            left: 900,
            top: 500,
            right: 946,
            bottom: 530,
        };
        let (x, y) = place_the_tooltip(anchor, panel, work, Some((923, 515)), 96);
        assert_eq!(y, 500 - 6 - 23, "the panel hangs above the button");
        assert_eq!(x, (900 + 946 - 160) / 2, "and is centred on it");

        // Pin at the work area's top edge: no room above -> panel beside the button, inside the work
        // area and off the cursor.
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

        // Button at the left edge: no room left -> panel takes the right.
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

        // Work area too narrow for either side: panel shifted vertically off the cursor.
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

    /// `place_the_text_tooltip`: below the caption strip, centred on the run, may be wider than the
    /// pin window, flips above when the work area has no room below, and clamps to the work area.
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

    /// `show_the_tooltip` copies the panel's pixels into a pin-owned popup at the placed box; `hide_the_tooltip_popup` hides it
    /// and `take_the_strips_down` forgets its layered surface.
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

        // `take_the_strips_up` registers `STRIP_CLASS`, which the popup is made from.
        unsafe { take_the_strips_up(pin) };

        // Alpha 1/255: popup is on the desktop and effectively transparent.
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

    /// `the_popup_at`: client corner + resize row in screen coords, width and caption height floored
    /// at 1 (never a zero-row box).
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
