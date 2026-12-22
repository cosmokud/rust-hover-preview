//! The chrome bar a hovered preview wears (see `Information -> Chrome Bar`).
//!
//! It is a small layered window of its own, carried above the hover's picture the way a pin's
//! caption is carried above its band (see `pin_chrome_strips`): the hover's media may be the
//! layered preview window, a top-level host carrying a player's picture, or the browser window a
//! page is drawn in, and one strip above all three keeps the bar in one place whichever kind the
//! hover turned out to be. Its pixels are painted by `pin_chrome::paint_hover_chrome` from the
//! same palette and title layout as a pin's caption, with no command buttons — a hover is not a
//! window the user is working in.
//!
//! There are three kinds of chrome. `ChromeBar` is the opaque title bar that takes its own rows
//! above the preview: `apply_bar_layout` shrinks the media into the box left below it, so the
//! strip never overlaps a pixel of the file. `ChromeBarTransparent` draws the same bar
//! translucent over the top of the preview without changing the layout, its transparency read
//! from `hover_chrome_transparency`. `PreviewFooter` draws a themed footer underneath the
//! preview carrying the file's name and facts: one line written like the bar, or two to five
//! columns of facts (see `pin_chrome::hover_footer_columns_layout`). The footer sits below the
//! preview in open room and is moved up over the preview's own bottom rows when the preview is
//! hugging the bottom of the display, so its pixels are never lost past the screen edge; wrapped
//! columns may still run past the display. `None` draws no chrome at all, which is the default.
//!
//! The bar follows the window the hover is actually showing: `sync` asks which of the preview
//! window, the hover film host or the browser is visible and places the strip against that
//! window's client box. Pinning takes the hover's chrome down, and the strip is hidden whenever
//! no hover is on screen.

use super::*;
use crate::config::config::HoverChromeBar;
use crate::text::pin_chrome::{self, ChromePalette};
use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Mutex;
use windows::core::w;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

/// The bits of one hover's chrome that are captured when the hover begins: the file's name, the
/// facts its verbosity asks for, and how the bar is drawn.
#[derive(Clone)]
struct HoverChromeState {
    title: String,
    detail: String,
    /// The facts one by one, which is what the columns footer flows into its columns; `detail`
    /// is the same facts joined with ` · ` for the bar and the single-line footer.
    items: Vec<String>,
    style: HoverChromeBar,
    transparency: u32,
    dpi: u32,
}

static HOVER_CHROME_STATE: Mutex<Option<HoverChromeState>> = Mutex::new(None);
static HOVER_CHROME_HWND: AtomicIsize = AtomicIsize::new(0);

thread_local! {
    /// The GDI surface the bar's name and facts are painted into, kept between hovers.
    static HOVER_CHROME_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// What the strip's layered surface was last painted from, so an animated hover's frame
    /// cadence does not re-measure and re-draw the title sixty times a second.
    static HOVER_CHROME_PAINTED: RefCell<Option<HoverChromePainted>> = const { RefCell::new(None) };
    /// The footer's columns layout and what it was measured from, so an animated hover does not
    /// re-measure every line of its footer on every frame cadence.
    static HOVER_FOOTER_LAYOUT: RefCell<Option<(HoverFooterLayoutKey, pin_chrome::HoverFooterLayout)>> =
        const { RefCell::new(None) };
}

#[derive(PartialEq, Eq)]
struct HoverFooterLayoutKey {
    width: i32,
    dpi: u32,
    columns: usize,
    title: String,
    items: Vec<String>,
}

/// The columns footer layout for this hover at this width, measured the first time and kept
/// while every input it was measured from stands: a film plays at the frame cadence and its
/// footer has no business asking GDI for every line's width sixty times a second.
fn cached_hover_footer_layout(
    media_w: i32,
    state: &HoverChromeState,
    columns: usize,
) -> pin_chrome::HoverFooterLayout {
    let key = HoverFooterLayoutKey {
        width: media_w,
        dpi: state.dpi,
        columns,
        title: state.title.clone(),
        items: state.items.clone(),
    };
    HOVER_FOOTER_LAYOUT.with(|cell| {
        let mut held = cell.borrow_mut();
        if let Some((cached, layout)) = held.as_ref() {
            if *cached == key {
                return layout.clone();
            }
        }
        let layout = pin_chrome::hover_footer_columns_layout(
            media_w,
            state.dpi,
            &state.title,
            &state.items,
            columns,
        );
        *held = Some((key, layout.clone()));
        layout
    })
}

#[derive(PartialEq, Eq)]
struct HoverChromePainted {
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    dpi: u32,
    opacity: u8,
    title: String,
    detail: String,
    items: Vec<String>,
    style: HoverChromeBar,
    background: [u8; 3],
    foreground: [u8; 3],
    accent: [u8; 3],
    number: [u8; 3],
    dark: bool,
}

impl HoverChromePainted {
    fn of(
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        state: &HoverChromeState,
        opacity: u8,
        palette: &ChromePalette,
    ) -> Self {
        Self {
            x,
            y,
            width,
            height,
            dpi: state.dpi,
            opacity,
            title: state.title.clone(),
            detail: state.detail.clone(),
            items: state.items.clone(),
            style: state.style,
            background: palette.background,
            foreground: palette.foreground,
            accent: palette.accent,
            number: palette.number,
            dark: palette.dark,
        }
    }

    fn matches(
        &self,
        rect: (i32, i32, i32, i32),
        state: &HoverChromeState,
        opacity: u8,
        palette: &ChromePalette,
    ) -> bool {
        let (x, y, width, height) = rect;
        self.x == x
            && self.y == y
            && self.width == width
            && self.height == height
            && self.dpi == state.dpi
            && self.opacity == opacity
            && self.title == state.title
            && self.detail == state.detail
            && self.items == state.items
            && self.style == state.style
            && self.background == palette.background
            && self.foreground == palette.foreground
            && self.accent == palette.accent
            && self.number == palette.number
            && self.dark == palette.dark
    }
}

/// The height a hover preview's chrome bar occupies at a display's scale: the same strip height
/// a pinned window's caption takes (see `pinned_caption_height`).
pub(super) fn bar_height(dpi: u32) -> i32 {
    pinned_caption_height(dpi, None).max(1)
}

/// Take the hover's chrome down and forget the file it said, called when a hover is going away
/// or a pin takes the screen.
pub(super) fn clear() {
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = None;
    }
    unsafe { hide_strip() };
}

/// Hide the strip from a thread that does not own it — the Explorer hook's `hide_preview` runs
/// on its own thread and posts the preview window's hide; the strip's hide is posted the same
/// way so it never blocks that thread.
pub(super) fn hide_from_any_thread() {
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = None;
    }
    let hwnd = HOVER_CHROME_HWND.load(Ordering::SeqCst);
    if hwnd != 0 {
        let _ = unsafe { ShowWindowAsync(HWND(hwnd as *mut _), SW_HIDE) };
    }
}

/// Capture what this hover's chrome bar says before the load begins. Called on the preview loop
/// where the hover's `HoverFacts` are in hand, so the strip never opens a file on the paint path.
pub(super) fn prepare(path: &Path, hover: &HoverFacts, dpi: u32) {
    let title = path
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default();
    let style = hover.hover_chrome_bar;
    let (detail, items) = if style == HoverChromeBar::None {
        (String::new(), Vec::new())
    } else {
        let info = pin_info::capture_hover_info(path, hover, hover.hover_info_mode);
        let detail = info.detail_in_hover(hover.hover_info_mode);
        let items = info.detail_items_hover(hover.hover_info_mode);
        (detail, items)
    };
    let state = HoverChromeState {
        title,
        detail,
        items,
        style,
        transparency: hover.hover_chrome_transparency.min(100),
        dpi,
    };
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = Some(state);
    }
}

/// Fit a hover's planned layout around the opaque chrome bar: the bar takes the top `bar_height`
/// rows of the same box and the media is scaled to the width and height left beneath it, centred
/// horizontally and moved down by the bar's height. The preview therefore never grows past the
/// box it had and its pixels are the ones the bar reduces, rather than overlapping the media the
/// way `ChromeBarTransparent` does.
pub(super) fn apply_bar_layout(
    layout: PreviewLayout,
    style: HoverChromeBar,
    dpi: u32,
) -> PreviewLayout {
    if style != HoverChromeBar::ChromeBar {
        return layout;
    }
    let bar = bar_height(dpi) as u32;
    if layout.preview_w == 0 || layout.preview_h <= bar + 1 {
        return layout;
    }
    let old_w = layout.preview_w;
    let old_h = layout.preview_h;
    let available_h = old_h - bar;
    let scale = (available_h as f32 / old_h as f32).clamp(0.0, 1.0);
    let media_w = ((old_w as f32 * scale).round() as u32).clamp(1, old_w);
    let media_h = ((old_h as f32 * scale).round() as u32).clamp(1, available_h);
    PreviewLayout {
        pos_x: layout.pos_x + (old_w.saturating_sub(media_w) / 2) as i32,
        pos_y: layout.pos_y + bar as i32,
        max_width: layout.max_width.min(media_w),
        max_height: layout.max_height.min(media_h),
        preview_w: media_w,
        preview_h: media_h,
    }
}

/// Whether a preview layout was adjusted for the opaque bar, which is what makes the loader
/// target the adjusted media box directly rather than re-applying its scale share to the room.
pub(super) fn is_opaque_bar(style: HoverChromeBar) -> bool {
    style == HoverChromeBar::ChromeBar
}

/// Paint and place the hover's chrome bar over whatever window the hover is showing in. Called
/// once per preview loop tick after the windows have been placed; a hidden or pinned preview
/// leaves nothing of the strip on screen.
pub(super) unsafe fn sync() {
    if pinned() || pin_window::pin_take_up_in_flight() || custom_preview::has_live_preview() {
        hide_strip();
        return;
    }
    let state = HOVER_CHROME_STATE.lock().ok().and_then(|held| held.clone());
    let Some(state) = state else {
        hide_strip();
        return;
    };
    if state.style == HoverChromeBar::None {
        hide_strip();
        return;
    }
    let Some((media_x, media_y, media_w, media_h)) = visible_media_rect() else {
        hide_strip();
        return;
    };
    if media_w <= 1 || media_h <= 1 {
        hide_strip();
        return;
    }

    let bar_h = bar_height(state.dpi);
    let footer_layout = match state.style {
        HoverChromeBar::PreviewFooter(mode) => mode
            .columns()
            .map(|columns| cached_hover_footer_layout(media_w, &state, columns)),
        _ => None,
    };
    let (width, height) = match &footer_layout {
        Some(layout) => (layout.width.max(1), layout.height.max(1)),
        None => (media_w.max(1), bar_h.max(1)),
    };
    let (x, y, opacity) = match state.style {
        HoverChromeBar::ChromeBar => (media_x, media_y - bar_h, 255u8),
        HoverChromeBar::ChromeBarTransparent => {
            let transparent = state.transparency.min(100);
            let opacity = (((100 - transparent) * 255 + 50) / 100).min(255) as u8;
            (media_x, media_y, opacity)
        }
        HoverChromeBar::PreviewFooter(_) => {
            // Under the preview in the room below it; when the preview hugs the bottom of the
            // display the footer moves up over the preview's own bottom rows rather than being
            // cut off past the screen edge. A footer taller than the whole display still keeps
            // its top at the work area's top, so its last wrapped columns may run past the
            // screen as intended.
            let bounds = work_area_at(media_x + media_w / 2, media_y + media_h / 2);
            let desired_y = media_y + media_h;
            let lowest_top = (bounds.bottom - height).max(bounds.top);
            (media_x, desired_y.min(lowest_top), 255u8)
        }
        HoverChromeBar::None => return,
    };
    if opacity == 0 {
        hide_strip();
        return;
    }
    let Some(palette) = ChromePalette::current() else {
        hide_strip();
        return;
    };
    let Some(strip) = ensure_strip() else {
        hide_strip();
        return;
    };
    let up_to_date = HOVER_CHROME_PAINTED.with(|cell| {
        cell.borrow()
            .as_ref()
            .is_some_and(|last| last.matches((x, y, width, height), &state, opacity, &palette))
    });
    let visible = IsWindowVisible(strip).as_bool();
    if !up_to_date || !visible {
        let width_u = width.max(1) as u32;
        let height_u = height.max(1) as u32;
        let length = width_u as usize * height_u as usize * 4;
        let Some(bits) = ensure_layered_surface(strip.0 as isize, width_u, height_u) else {
            hide_strip();
            return;
        };
        let painted_ok = HOVER_CHROME_SURFACE.with(|cell| {
            let mut held = cell.borrow_mut();
            let resized = held
                .as_ref()
                .map(|surface| surface.width != width_u || surface.height != height_u)
                .unwrap_or(true);
            if resized {
                *held = DibSurface::create(width_u, height_u);
            }
            let Some(surface) = held.as_ref() else {
                return false;
            };
            if let Some(layout) = footer_layout.as_ref() {
                pin_chrome::paint_hover_footer_columns(surface, &palette, layout, state.dpi);
            } else {
                pin_chrome::paint_hover_chrome(
                    surface,
                    &palette,
                    &state.title,
                    &state.detail,
                    state.dpi,
                    opacity,
                );
            }
            let source =
                unsafe { std::slice::from_raw_parts(pin_chrome::surface_pixels(surface), length) };
            let target = unsafe { std::slice::from_raw_parts_mut(bits, length) };
            target.copy_from_slice(source);
            true
        });
        if !painted_ok {
            hide_strip();
            return;
        }
        let Some(mem_dc) = layered_surface_dc(strip.0 as isize) else {
            hide_strip();
            return;
        };
        let dst = POINT { x, y };
        let size = SIZE {
            cx: width.max(1),
            cy: height.max(1),
        };
        let src = POINT { x: 0, y: 0 };
        let blend = BLENDFUNCTION {
            BlendOp: AC_SRC_OVER as u8,
            BlendFlags: 0,
            SourceConstantAlpha: 255,
            AlphaFormat: AC_SRC_ALPHA as u8,
        };
        let _ = UpdateLayeredWindow(
            strip,
            None,
            Some(&dst),
            Some(&size),
            mem_dc,
            Some(&src),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        );
        HOVER_CHROME_PAINTED.with(|cell| {
            *cell.borrow_mut() = Some(HoverChromePainted::of(
                x, y, width, height, &state, opacity, &palette,
            ));
        });
    }

    // Kept above the media on every tick: the hover film host is a topmost window of its own and
    // the browser is raised by its process, so the strip reasserts its band rather than trusting
    // the order of a show that happened once.
    let _ = SetWindowPos(
        strip,
        HWND_TOPMOST,
        x,
        y,
        width.max(1),
        height.max(1),
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );
    if !IsWindowVisible(strip).as_bool() {
        let _ = ShowWindow(strip, SW_SHOWNOACTIVATE);
    }
}

/// Hide the strip and forget what it was painted with, so the next hover paints afresh.
unsafe fn hide_strip() {
    HOVER_CHROME_PAINTED.with(|cell| {
        *cell.borrow_mut() = None;
    });
    let raw = HOVER_CHROME_HWND.load(Ordering::SeqCst);
    if raw == 0 {
        return;
    }
    let hwnd = HWND(raw as *mut _);
    if IsWindow(hwnd).as_bool() && IsWindowVisible(hwnd).as_bool() {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }
}

/// The client box of the window the hover is actually showing in, if anything of the hover is on
/// screen: the hover film host when it is drawing, the browser window when a page runs, or the
/// layered preview window itself for every kind this app paints.
unsafe fn visible_media_rect() -> Option<(i32, i32, i32, i32)> {
    if let Some(host) = hover_film_host::hover_film_host() {
        if IsWindow(host).as_bool() && IsWindowVisible(host).as_bool() {
            if let Some(rect) = client_rect(host) {
                return Some(rect);
            }
        }
    }
    let engine = webview_preview::showing_hwnd();
    if engine != 0 && webview_preview::showing_path().is_some() {
        let hwnd = HWND(engine as *mut _);
        if IsWindow(hwnd).as_bool() && IsWindowVisible(hwnd).as_bool() {
            if let Some(rect) = client_rect(hwnd) {
                return Some(rect);
            }
        }
    }
    let raw = PREVIEW_HWND.load(Ordering::SeqCst);
    if raw != 0 {
        let hwnd = HWND(raw as *mut _);
        if IsWindow(hwnd).as_bool() && IsWindowVisible(hwnd).as_bool() {
            let loading = CURRENT_MEDIA
                .lock()
                .ok()
                .map(|guard| {
                    guard.as_ref().map(|media| {
                        matches!(media.media_type, MediaType::Loading | MediaType::Unplayable)
                    })
                })
                .unwrap_or(Some(false))?;
            if loading {
                return None;
            }
            if let Some(rect) = client_rect(hwnd) {
                return Some(rect);
            }
        }
    }
    None
}

/// A window's client area in screen coordinates, which is the box the hover's pixels occupy.
unsafe fn client_rect(hwnd: HWND) -> Option<(i32, i32, i32, i32)> {
    let mut rect = RECT::default();
    GetClientRect(hwnd, &mut rect).ok()?;
    let width = (rect.right - rect.left).max(0);
    let height = (rect.bottom - rect.top).max(0);
    if width == 0 || height == 0 {
        return None;
    }
    let mut origin = POINT { x: 0, y: 0 };
    let _ = ClientToScreen(hwnd, &mut origin);
    Some((origin.x, origin.y, width, height))
}

unsafe extern "system" fn hover_chrome_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    DefWindowProcW(hwnd, message, wparam, lparam)
}

/// The strip window, made the first time a hover needs one and kept for the process's life.
unsafe fn ensure_strip() -> Option<HWND> {
    let raw = HOVER_CHROME_HWND.load(Ordering::SeqCst);
    if raw != 0 {
        let hwnd = HWND(raw as *mut _);
        if IsWindow(hwnd).as_bool() {
            return Some(hwnd);
        }
    }
    static REGISTERED: std::sync::Once = std::sync::Once::new();
    REGISTERED.call_once(|| {
        let Ok(hinstance) = GetModuleHandleW(None) else {
            return;
        };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(hover_chrome_proc),
            hInstance: hinstance.into(),
            lpszClassName: w!("RustHoverPreviewHoverChrome"),
            ..Default::default()
        };
        let _ = RegisterClassExW(&class);
    });
    let hinstance = GetModuleHandleW(None).ok()?;
    let hwnd = CreateWindowExW(
        WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT | WS_EX_TOPMOST,
        w!("RustHoverPreviewHoverChrome"),
        w!("RustHoverPreviewHoverChrome"),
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
    .ok()?;
    HOVER_CHROME_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
    Some(hwnd)
}

/// Give back the GDI surface the bar's text is painted on once nothing of the app's is on
/// screen (see `release_idle_surfaces`).
pub(super) fn release_surface() {
    HOVER_CHROME_SURFACE.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    HOVER_CHROME_PAINTED.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    HOVER_FOOTER_LAYOUT.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    fn planned() -> PreviewLayout {
        PreviewLayout {
            pos_x: 100,
            pos_y: 200,
            max_width: 400,
            max_height: 300,
            preview_w: 400,
            preview_h: 300,
        }
    }

    #[test]
    fn an_opaque_bar_takes_its_rows_out_of_the_planned_preview() {
        let layout = apply_bar_layout(planned(), HoverChromeBar::ChromeBar, 96);
        let bar = bar_height(96);
        assert_eq!(bar, 30);
        assert_eq!(layout.pos_y, 200 + bar);
        assert_eq!(layout.preview_h, (300 - bar) as u32);
        assert_eq!(layout.preview_w, 360, "the same aspect is kept, centred");
        assert_eq!(layout.pos_x, 120);
        assert!(
            layout.pos_y - bar >= 200 && layout.pos_y + layout.preview_h as i32 <= 500,
            "the bar and the media stay inside the planned box"
        );
    }

    #[test]
    fn the_transparent_bar_and_none_leave_the_layout_alone() {
        assert_eq!(
            apply_bar_layout(planned(), HoverChromeBar::ChromeBarTransparent, 96),
            planned()
        );
        assert_eq!(
            apply_bar_layout(planned(), HoverChromeBar::None, 96),
            planned()
        );
        for mode in crate::config::config::HoverFooterMode::ALL {
            let footer = HoverChromeBar::PreviewFooter(mode);
            assert_eq!(apply_bar_layout(planned(), footer, 96), planned());
            assert!(!is_opaque_bar(footer));
        }
    }
}
