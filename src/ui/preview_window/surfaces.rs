//! Reusable layered-window DIB surfaces (`LayeredSurface`) and pixel capture (`screen_pixels`,
//! `print_window_pixels`) for preview layers. INVARIANT: every cache here is `thread_local!`
//! (preview thread only); `DibSurface` is `src/text/text_paint.rs::DibSurface`.

use super::*;

/// Drop every layered-window and scratch surface this thread keeps between paints.
/// CONTRACT: preview-thread only, called only when nothing of this app's is on screen (guard in
/// `src/ui/preview_window.rs::release_idle_surfaces`, the only caller); a borrowed cell is skipped.
pub(super) fn release_layered_surfaces() {
    LAYERED_SURFACES.with(|cell| {
        if let Ok(mut surfaces) = cell.try_borrow_mut() {
            surfaces.clear();
            surfaces.shrink_to_fit();
        }
    });
    OVERLAY_SCRATCH.with(|cell| {
        if let Ok(mut scratch) = cell.try_borrow_mut() {
            scratch.clear();
            scratch.shrink_to_fit();
        }
    });

    macro_rules! release_surface {
        ($surface:ident) => {
            $surface.with(|cell| {
                if let Ok(mut held) = cell.try_borrow_mut() {
                    *held = None;
                }
            });
        };
    }
    release_surface!(CHROME_SURFACE);
    release_surface!(TRANSPORT_SURFACE);
    release_surface!(VOLUME_SURFACE);
    release_surface!(FPS_SURFACE);
    release_surface!(TOOLTIP_SURFACE);
    release_surface!(MENU_SURFACE);
    release_surface!(MENU_WINDOW_SURFACE);
    release_surface!(FIND_SURFACE);
}

/// Cached layered-window surface: one memory DC with one DIB section selected into it, replaced
/// when `ensure_layered_surface` is asked for another size.
///
/// UNIT: top-down 32-bit `BI_RGB` DIB (`biHeight = -height`), `width * height * 4` bytes, B,G,R,A.
///
/// INVARIANT: `bits`/`mem_dc` valid until resize, eviction, `forget_layered_surface` or
/// `release_layered_surfaces`; never hold across ticks. WHY cached: `render_layered_preview_at`
/// repaints per frame and a fresh DC + DIB would churn a display-sized buffer.
pub(super) struct LayeredSurface {
    pub(super) mem_dc: HDC,
    pub(super) bitmap: HBITMAP,
    pub(super) old_bitmap: HGDIOBJ,
    pub(super) bits: *mut u8,
    pub(super) width: u32,
    pub(super) height: u32,
}

impl Drop for LayeredSurface {
    fn drop(&mut self) {
        // SAFETY: `mem_dc`/`bitmap`/`old_bitmap` come from `ensure_layered_surface` (or a failed
        // `SelectObject`); restore the DC's previous bitmap if any, then delete DIB and DC.
        unsafe {
            if !self.old_bitmap.0.is_null() {
                let _ = SelectObject(self.mem_dc, self.old_bitmap);
            }
            let _ = DeleteObject(self.bitmap);
            let _ = DeleteDC(self.mem_dc);
        }
    }
}

thread_local! {
    /// Per-thread cache of layered surfaces keyed by window handle (`isize`), kept between repaints
    /// and capped at `LAYERED_SURFACE_WINDOWS` by `ensure_layered_surface` (oldest evicted). Users:
    /// preview/pin window, hover chrome bar, bubble, menu window, info panel, four strips, caption
    /// and tooltip popups. WHY: avoids a display-sized `width * height * 4` allocation per frame.
    pub(super) static LAYERED_SURFACES: RefCell<Vec<(isize, LayeredSurface)>> = const { RefCell::new(Vec::new()) };
    /// Reusable pixel box for the streaming spinner (bottom-right corner):
    /// `render_layered_preview_at` copies only `spinner_overlay_box`, draws the arc there, and
    /// composites it back. WHY: a KB-sized copy instead of a ~33 MB 4K frame copy every 83 ms
    /// (`event_loop.rs`).
    pub(super) static OVERLAY_SCRATCH: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
    /// Caption strip's `DibSurface`: `pin_chrome` paints the caption (GDI text),
    /// `pin_chrome_strips.rs::paint_a_strip` copies it into the strip's (or caption popup's) layer.
    pub(super) static CHROME_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Transport strip's `DibSurface`, kept like `CHROME_SURFACE`. Separate because caption and
    /// transport are painted in turn; one shared surface would be rebuilt for each.
    pub(super) static TRANSPORT_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Volume popup's `DibSurface`, popup-footprint sized and carried by the volume strip; cleared
    /// to zero before each paint because `paint_volume_popup` blends onto transparency (`paint.rs`).
    pub(super) static VOLUME_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// FPS popup's `DibSurface` (same geometry/carry as `VOLUME_SURFACE`), cleared to zero before
    /// each paint; the pace number is GDI text (`pin_chrome::paint_fps_popup_text`).
    pub(super) static FPS_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// In-surface caption tooltip's `DibSurface`, panel-sized for GDI text. Cleared to zero before
    /// each use: `pin_chrome::paint_tooltip` carries non-zero-alpha pixels only (no stale ghosting).
    pub(super) static TOOLTIP_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Bubble menu's `DibSurface`: panel-sized, GDI row labels need a DC. Cleared to zero before
    /// each use (`pin_bubble.rs`), same reason as `TOOLTIP_SURFACE`.
    pub(super) static MENU_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// `pin_menu_window`'s `DibSurface`, separate from `MENU_SURFACE` because bubble and menu window
    /// paint in turn; cleared to zero before each use (`pin_menu_window.rs`).
    pub(super) static MENU_WINDOW_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Find bar's `DibSurface`, sized by `pin_chrome::find_bar_surface_size` (card + tooltip row),
    /// GDI text; cleared to zero before each use because `paint_find_bar` carries non-zero alpha
    /// (`paint.rs`).
    pub(super) static FIND_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
}

/// Pixels the composed desktop shows in screen rectangle `area`, or `None` when empty, DIB creation
/// fails, or `BitBlt` fails.
/// UNIT: `area` in screen px (`GetDC(NULL)`); returns top-down 32-bit BGRA `(pixels, width, height)`,
/// `width * height * 4` bytes.
/// WHY desktop `BitBlt`: `src/ui/preview_window/still_probe.rs::the_pin_is_lit` measures what the
/// user sees; D3D/WebView2/layered windows answer a window capture black or empty.
/// GOTCHA: GDI writes colour only; alpha is not opacity — premultiplied callers must fill it in.
pub(super) fn screen_pixels(area: RECT) -> Option<(Vec<u8>, u32, u32)> {
    let width = (area.right - area.left).max(0) as u32;
    let height = (area.bottom - area.top).max(0) as u32;
    if width == 0 || height == 0 {
        return None;
    }

    let surface = DibSurface::create(width, height)?;

    // SAFETY: `surface` is this call's own `width` x `height` DIB (`bits()` valid for
    // `width * height * 4` bytes); the screen DC is released before return whatever `BitBlt`
    // answers.
    unsafe {
        let screen = windows::Win32::Graphics::Gdi::GetDC(HWND(std::ptr::null_mut()));
        let copied = windows::Win32::Graphics::Gdi::BitBlt(
            surface.dc,
            0,
            0,
            width as i32,
            height as i32,
            screen,
            area.left,
            area.top,
            SRCCOPY,
        )
        .is_ok();
        let _ = windows::Win32::Graphics::Gdi::ReleaseDC(HWND(std::ptr::null_mut()), screen);
        // ORDER: flush batched GDI (`BitBlt`) before reading the DIB bits, which is not a GDI call.
        let _ = GdiFlush();

        if !copied {
            return None;
        }

        let pixels =
            std::slice::from_raw_parts(surface.bits(), width as usize * height as usize * 4)
                .to_vec();
        Some((pixels, width, height))
    }
}

/// Cap on `LAYERED_SURFACES` entries: adding a new window's surface evicts the oldest entry (FIFO
/// on insertion, see `ensure_layered_surface`). More than 7 distinct windows can request one
/// (preview/pin window, hover chrome bar, bubble, menu window, info panel, four strips, popups), so
/// an evicted window's surface is dropped and rebuilt on its next paint.
pub(super) const LAYERED_SURFACE_WINDOWS: usize = 7;

/// DIB bits for a `width` x `height` frame in the cached `LayeredSurface` for `window`, reused
/// when the size is unchanged.
/// CONTRACT: `None` when DC/DIB creation or the bit pointer fails (handles released); callers skip
/// the frame. A size change drops the old surface for `window`; at `LAYERED_SURFACE_WINDOWS` the
/// oldest entry is evicted first (FIFO on insertion; same-size hits do not reorder, not LRU).
///
/// UNIT: top-down 32-bit `BI_RGB`, `width * height * 4` bytes, B,G,R,A; bitmap stays selected in
/// `mem_dc` for `UpdateLayeredWindow` (`layered_surface_dc`). Returned pointer dies at next resize,
/// eviction, `forget_layered_surface` or `release_layered_surfaces`.
pub(super) fn ensure_layered_surface(window: isize, width: u32, height: u32) -> Option<*mut u8> {
    LAYERED_SURFACES.with(|cell| {
        let mut surfaces = cell.borrow_mut();

        if let Some((_, existing)) = surfaces.iter().find(|(key, _)| *key == window) {
            if existing.width == width && existing.height == height {
                return Some(existing.bits);
            }
        }

        // Drop this window's previous surface (frees its DC/bitmap); other windows' entries stay.
        surfaces.retain(|(key, _)| *key != window);
        while surfaces.len() >= LAYERED_SURFACE_WINDOWS {
            surfaces.remove(0);
        }

        let bmi = BITMAPINFO {
            bmiHeader: BITMAPINFOHEADER {
                biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                biWidth: width as i32,
                biHeight: -(height as i32),
                biPlanes: 1,
                biBitCount: 32,
                biCompression: BI_RGB.0,
                biSizeImage: 0,
                biXPelsPerMeter: 0,
                biYPelsPerMeter: 0,
                biClrUsed: 0,
                biClrImportant: 0,
            },
            bmiColors: [Default::default()],
        };

        // SAFETY: handles are created in this block (`CreateCompatibleDC`, `CreateDIBSection`) and
        // owned by the `LayeredSurface` pushed below; `Drop` frees them. `CreateDIBSection` writes
        // the bit pointer to `bits`, and `SelectObject` keeps the bitmap selected in `mem_dc`.
        unsafe {
            let mem_dc = CreateCompatibleDC(None);
            if mem_dc.0.is_null() {
                return None;
            }

            let mut bits: *mut core::ffi::c_void = ptr::null_mut();
            let Ok(bitmap) = CreateDIBSection(mem_dc, &bmi, DIB_RGB_COLORS, &mut bits, None, 0)
            else {
                let _ = DeleteDC(mem_dc);
                return None;
            };

            if bits.is_null() {
                let _ = DeleteObject(bitmap);
                let _ = DeleteDC(mem_dc);
                return None;
            }

            // GOTCHA: keep the bitmap selected for the surface's lifetime;
            // `UpdateLayeredWindow` reads it through `mem_dc`.
            let old_bitmap = SelectObject(mem_dc, bitmap);

            surfaces.push((
                window,
                LayeredSurface {
                    mem_dc,
                    bitmap,
                    old_bitmap,
                    bits: bits as *mut u8,
                    width,
                    height,
                },
            ));

            Some(bits as *mut u8)
        }
    })
}

/// Drop the cached layered surface for `window` (destroyed/retired handle), freeing its DC and DIB
/// before the handle is reused. GOTCHA: skips a currently borrowed cell (`try_borrow_mut`).
pub(super) fn forget_layered_surface(window: isize) {
    LAYERED_SURFACES.with(|cell| {
        if let Ok(mut surfaces) = cell.try_borrow_mut() {
            surfaces.retain(|(key, _)| *key != window);
        }
    });
}

/// Memory DC of the cached `LayeredSurface` for `window`, or `None` when no entry exists. It is
/// the DC whose selected bitmap `UpdateLayeredWindow` reads (`ensure_layered_surface`).
pub(super) fn layered_surface_dc(window: isize) -> Option<HDC> {
    LAYERED_SURFACES.with(|cell| {
        cell.borrow()
            .iter()
            .find(|(key, _)| *key == window)
            .map(|(_, surface)| surface.mem_dc)
    })
}

/// Copy cached layered-surface pixels for `window` out of this process's DIB (never the desktop DC).
/// UNIT: BGRA, top-down, `width * height * 4` bytes; `None` if no entry, zero size or null bits.
/// Caller: `src/ui/preview_window/pin_taskbar_mirror.rs::capture_window_pixels`.
pub(super) fn layered_surface_pixels(window: isize) -> Option<(Vec<u8>, u32, u32)> {
    LAYERED_SURFACES.with(|cell| {
        let surfaces = cell.borrow();
        let (_, surface) = surfaces.iter().find(|(key, _)| *key == window)?;
        if surface.width == 0 || surface.height == 0 || surface.bits.is_null() {
            return None;
        }
        let len = surface.width as usize * surface.height as usize * 4;
        // SAFETY: `surface.bits` is valid for `width * height * 4` bytes for as long as the
        // `RefCell` borrow and the cached surface live.
        let pixels = unsafe { std::slice::from_raw_parts(surface.bits, len) }.to_vec();
        Some((pixels, surface.width, surface.height))
    })
}

/// Per-window offscreen capture of the client area into `(pixels, width, height)`; overlapping
/// windows never appear (unlike desktop `BitBlt` in `screen_pixels`). Tries
/// `PrintWindow(PW_CLIENTONLY | PW_RENDERFULLCONTENT)`, then `PW_RENDERFULLCONTENT` alone; `None`
/// on zero-size client rect, DIB failure, or both failing.
/// UNIT: `GetClientRect` px; top-down 32-bit BGRA, `width * height * 4` bytes. Callers:
/// `src/ui/preview_window/pin_taskbar_mirror.rs::capture_window_pixels`.
pub(super) fn print_window_pixels(hwnd: HWND) -> Option<(Vec<u8>, u32, u32)> {
    const PW_CLIENTONLY: u32 = 0x1;
    const PW_RENDERFULLCONTENT: u32 = 0x2;

    #[link(name = "user32")]
    extern "system" {
        fn PrintWindow(hwnd: HWND, hdc_blt: HDC, flags: u32) -> windows::Win32::Foundation::BOOL;
    }

    let mut area = RECT::default();
    unsafe { windows::Win32::UI::WindowsAndMessaging::GetClientRect(hwnd, &mut area) }.ok()?;
    let width = (area.right - area.left).max(0) as u32;
    let height = (area.bottom - area.top).max(0) as u32;
    if width == 0 || height == 0 {
        return None;
    }

    let surface = DibSurface::create(width, height)?;
    // SAFETY: `surface.dc` is this call's own DIB section DC of `width * height` pixels;
    // `PrintWindow` writes into it, and `GdiFlush` makes those writes visible to the non-GDI
    // `surface.bits()` read below.
    unsafe {
        let ok = PrintWindow(hwnd, surface.dc, PW_CLIENTONLY | PW_RENDERFULLCONTENT).as_bool()
            || PrintWindow(hwnd, surface.dc, PW_RENDERFULLCONTENT).as_bool();
        let _ = GdiFlush();
        if !ok {
            return None;
        }
        let pixels =
            std::slice::from_raw_parts(surface.bits(), width as usize * height as usize * 4)
                .to_vec();
        Some((pixels, width, height))
    }
}
