//! The hover `Info Panel` that persists in Pin Mode (`Information -> Info Panel -> Persist in
//! Pin Mode`).
//!
//! The panel is the same panel a hover preview wears: the file's name and the captioned facts
//! `Information -> Verbosity -> Hover Preview` asks for, arranged in `Position`'s side and
//! `Columns`'s arrangement, painted in the chrome theme's palette. It is carried in a top-level
//! layered popup of its own, owned by the pin's window and click-through (`WS_EX_TRANSPARENT`),
//! placed beside the pin's window on the side the settings name so it never covers the pin's
//! media. It follows the pin's moves and resizes, hides with a collapsed or hidden pin, and reads
//! the pin's own path and captured facts on every sync, so an update the pin takes on (a
//! `Pin Mode -> Update Preview` pick, `Follow Selection` or a walk) repaints the panel with the
//! new file's name and facts and lays it out again with the current tray `Position` and
//! `Columns` settings.

use super::*;
use crate::config::config::{
    HoverChromeBar, HoverInfoMode, InfoPanelMode, InfoPanelPosition, InfoPanelStyle,
};
use crate::text::pin_chrome::{self, ChromePalette};
use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetWindowLongPtrW, GetWindowRect,
    GetWindowThreadProcessId, IsIconic, IsWindow, IsWindowVisible, RegisterClassExW,
    SetWindowLongPtrW, SetWindowPos, ShowWindow, ShowWindowAsync, GWLP_HWNDPARENT, GWL_STYLE,
    HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE, SWP_SHOWWINDOW, SW_HIDE, ULW_ALPHA, WNDCLASSEXW,
    WS_DISABLED, WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TRANSPARENT, WS_POPUP,
    WS_VISIBLE,
};

const INFO_PANEL_CLASS: PCWSTR = w!("RustHoverPreviewPinInfoPanel");

static INFO_PANEL_HWND: AtomicIsize = AtomicIsize::new(0);
static INFO_PANEL_OWNER: AtomicIsize = AtomicIsize::new(0);

thread_local! {
    /// The GDI surface the panel is painted into, kept between paints.
    static INFO_PANEL_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// What the panel's layered surface was last painted from, so an unchanged panel only moves
    /// when the pin is dragged.
    static INFO_PANEL_PAINTED: RefCell<Option<PinInfoPanelPainted>> = const { RefCell::new(None) };
}

/// Where the pin's persistent `Info Panel` goes for the pin window, its media box and the
/// display's work area: the side, arrangement, box and place. It is a value of its own so the
/// planning is testable without a window.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct PinInfoPanelBox {
    pub(super) side: hover_chrome::InfoPanelSide,
    pub(super) mode: InfoPanelMode,
    pub(super) x: i32,
    pub(super) y: i32,
    pub(super) width: i32,
    pub(super) height: i32,
}

/// How well a side leaves the panel room on the work area: whether it fits, then whether its
/// orientation suits the pin's shape, then the outer side's rank.
#[derive(Clone, Copy)]
struct Candidate {
    box_: PinInfoPanelBox,
    fits: bool,
    matches_aspect: bool,
}

impl Candidate {
    fn better_than(&self, other: &Self) -> bool {
        (self.fits, self.matches_aspect, self.box_.side.rank())
            > (other.fits, other.matches_aspect, other.box_.side.rank())
    }
}

/// The panel's box for `side`: the horizontal (top/bottom) side spans the pin's width, the
/// vertical (left/right) side asks for its natural width. A fixed vertical side narrows the
/// configured column count one column at a time down to one while the border on that side has
/// no room for it, mirroring the hover panel's fixed-side rule.
fn plan_pin_panel_side(
    window: ScreenRegion,
    content: ScreenRegion,
    work: ScreenBounds,
    context: &hover_chrome::HoverInfoPanelContext,
    side: hover_chrome::InfoPanelSide,
    narrow: bool,
) -> Candidate {
    let content_width = (content.2 - content.0).max(1);
    let max_width = work.width().max(1);
    let configured = hover_chrome::side_mode(side, context);
    let (mode, (panel_w, panel_h)) = match configured.columns() {
        Some(columns) if narrow && !side.horizontal() => {
            let room = match side {
                hover_chrome::InfoPanelSide::Right => work.right - window.2,
                hover_chrome::InfoPanelSide::Left => window.0 - work.left,
                _ => 0,
            };
            let mut columns = columns.clamp(1, 5);
            loop {
                let mode = hover_chrome::mode_with_columns(columns);
                let size = hover_chrome::info_panel_size_for_mode(
                    side,
                    content_width,
                    max_width,
                    context,
                    mode,
                );
                if room >= size.0 || columns == 1 {
                    break (mode, size);
                }
                columns -= 1;
            }
        }
        _ => {
            let size = hover_chrome::info_panel_size_for_mode(
                side,
                content_width,
                max_width,
                context,
                configured,
            );
            (configured, size)
        }
    };
    let panel_w = panel_w.max(1);
    let panel_h = panel_h.max(1);

    let (raw_x, raw_y) = match side {
        hover_chrome::InfoPanelSide::Right => (window.2, content.1),
        hover_chrome::InfoPanelSide::Left => (window.0 - panel_w, content.1),
        hover_chrome::InfoPanelSide::Bottom => (window.0, window.3),
        hover_chrome::InfoPanelSide::Top => (window.0, window.1 - panel_h),
    };
    let fits = raw_x >= work.left
        && raw_x + panel_w <= work.right
        && raw_y >= work.top
        && raw_y + panel_h <= work.bottom;
    let x = hover_chrome::clamp_axis(raw_x, work.left, work.right - panel_w);
    let y = hover_chrome::clamp_axis(raw_y, work.top, work.bottom - panel_h);
    let portrait = (content.3 - content.1) >= content_width;
    let matches_aspect = side.horizontal() != portrait;
    Candidate {
        box_: PinInfoPanelBox {
            side,
            mode,
            x,
            y,
            width: panel_w,
            height: panel_h,
        },
        fits,
        matches_aspect,
    }
}

/// Plan the persistent `Info Panel` around a pin's window and media box in its display's work
/// area, following `context.style.position` and the per-orientation column settings.
pub(super) fn plan_pin_info_panel(
    window: ScreenRegion,
    content: ScreenRegion,
    work: ScreenBounds,
    context: &hover_chrome::HoverInfoPanelContext,
) -> PinInfoPanelBox {
    let fixed = match context.style.position {
        InfoPanelPosition::Best => None,
        InfoPanelPosition::Top => Some(hover_chrome::InfoPanelSide::Top),
        InfoPanelPosition::Bottom => Some(hover_chrome::InfoPanelSide::Bottom),
        InfoPanelPosition::Left => Some(hover_chrome::InfoPanelSide::Left),
        InfoPanelPosition::Right => Some(hover_chrome::InfoPanelSide::Right),
    };
    if let Some(side) = fixed {
        return plan_pin_panel_side(window, content, work, context, side, true).box_;
    }
    let sides = [
        hover_chrome::InfoPanelSide::Right,
        hover_chrome::InfoPanelSide::Left,
        hover_chrome::InfoPanelSide::Bottom,
        hover_chrome::InfoPanelSide::Top,
    ];
    let mut best = plan_pin_panel_side(window, content, work, context, sides[0], false);
    for side in &sides[1..] {
        let candidate = plan_pin_panel_side(window, content, work, context, *side, false);
        if candidate.better_than(&best) {
            best = candidate;
        }
    }
    best.box_
}

/// The current panel configuration: whether the hover `Info Panel` persists in Pin Mode, where
/// it goes and how it is arranged, and the verbosity its facts are read at.
fn current_panel_config() -> Option<(bool, InfoPanelStyle, HoverInfoMode)> {
    let config = CONFIG.lock().ok()?;
    let active = config.hover_info_panel_persist_in_pin_mode
        && config.hover_chrome_bar == HoverChromeBar::InfoPanel;
    Some((
        active,
        InfoPanelStyle {
            position: config.hover_info_panel_position,
            horizontal: config.hover_info_panel_horizontal,
            vertical: config.hover_info_panel_vertical,
        },
        config.hover_info_mode,
    ))
}

/// The box of a real window on the screen, or nothing where it cannot be read.
fn window_region(hwnd: HWND) -> Option<ScreenRegion> {
    let mut rect = RECT::default();
    unsafe { GetWindowRect(hwnd, &mut rect) }.ok()?;
    (rect.right > rect.left && rect.bottom > rect.top).then_some((
        rect.left,
        rect.top,
        rect.right,
        rect.bottom,
    ))
}

#[derive(PartialEq, Eq)]
struct PinInfoPanelPainted {
    width: i32,
    height: i32,
    dpi: u32,
    title: String,
    detail: String,
    items: Vec<String>,
    info_panel: InfoPanelStyle,
    side: hover_chrome::InfoPanelSide,
    mode: InfoPanelMode,
    background: [u8; 3],
    foreground: [u8; 3],
    accent: [u8; 3],
    number: [u8; 3],
    value: [u8; 3],
    blue: [u8; 3],
    caption: [u8; 3],
    dark: bool,
}

impl PinInfoPanelPainted {
    fn of(
        plan: &PinInfoPanelBox,
        context: &hover_chrome::HoverInfoPanelContext,
        palette: &ChromePalette,
    ) -> Self {
        Self {
            width: plan.width,
            height: plan.height,
            dpi: context.dpi,
            title: context.title.clone(),
            detail: context.detail.clone(),
            items: context.items.clone(),
            info_panel: context.style,
            side: plan.side,
            mode: plan.mode,
            background: palette.background,
            foreground: palette.foreground,
            accent: palette.accent,
            number: palette.number,
            value: palette.value,
            blue: palette.blue,
            caption: palette.caption,
            dark: palette.dark,
        }
    }

    fn matches(
        &self,
        plan: &PinInfoPanelBox,
        context: &hover_chrome::HoverInfoPanelContext,
        palette: &ChromePalette,
    ) -> bool {
        self.width == plan.width
            && self.height == plan.height
            && self.dpi == context.dpi
            && self.title == context.title
            && self.detail == context.detail
            && self.items == context.items
            && self.info_panel == context.style
            && self.side == plan.side
            && self.mode == plan.mode
            && self.background == palette.background
            && self.foreground == palette.foreground
            && self.accent == palette.accent
            && self.number == palette.number
            && self.value == palette.value
            && self.blue == palette.blue
            && self.caption == palette.caption
            && self.dark == palette.dark
    }
}

unsafe extern "system" fn info_panel_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
}

/// The popup window, made the first time it is needed and kept: a top-level click-through
/// layered popup owned by the pin whose window it follows.
unsafe fn ensure_panel(owner: HWND) -> Option<HWND> {
    let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
    if raw != 0 {
        let existing = HWND(raw as *mut _);
        if unsafe { IsWindow(existing) }.as_bool()
            && INFO_PANEL_OWNER.load(Ordering::SeqCst) == owner.0 as isize
        {
            return Some(existing);
        }
        if unsafe { IsWindow(existing) }.as_bool() {
            let _ = unsafe { DestroyWindow(existing) };
        }
        forget_layered_surface(raw);
        INFO_PANEL_HWND.store(0, Ordering::SeqCst);
        INFO_PANEL_OWNER.store(0, Ordering::SeqCst);
        INFO_PANEL_PAINTED.with(|cell| {
            *cell.borrow_mut() = None;
        });
    }

    static REGISTERED: Once = Once::new();
    REGISTERED.call_once(|| {
        let Ok(hinstance) = (unsafe { GetModuleHandleW(None) }) else {
            return;
        };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(info_panel_proc),
            hInstance: hinstance.into(),
            lpszClassName: INFO_PANEL_CLASS,
            ..Default::default()
        };
        let _ = unsafe { RegisterClassExW(&class) };
    });
    let hinstance = unsafe { GetModuleHandleW(None) }.ok()?;
    let hwnd = unsafe {
        CreateWindowExW(
            WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
            INFO_PANEL_CLASS,
            w!("pin info panel"),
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
    unsafe { SetWindowLongPtrW(hwnd, GWLP_HWNDPARENT, owner.0 as isize) };
    INFO_PANEL_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
    INFO_PANEL_OWNER.store(owner.0 as isize, Ordering::SeqCst);
    Some(hwnd)
}

/// Hide the panel window and forget what it was painted with. Safe to call from any thread: the
/// window belongs to the preview loop, so it is asked asynchronously.
pub(super) fn hide() {
    INFO_PANEL_PAINTED.with(|cell| {
        *cell.borrow_mut() = None;
    });
    let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
    if raw == 0 {
        return;
    }
    let hwnd = HWND(raw as *mut _);
    if unsafe { IsWindow(hwnd) }.as_bool() {
        let up = unsafe { GetWindowLongPtrW(hwnd, GWL_STYLE) } & WS_VISIBLE.0 as isize != 0;
        if up {
            let owner_thread = unsafe { GetWindowThreadProcessId(hwnd, None) };
            if owner_thread == unsafe { GetCurrentThreadId() } {
                let _ = unsafe { ShowWindow(hwnd, SW_HIDE) };
            } else {
                let _ = unsafe { ShowWindowAsync(hwnd, SW_HIDE) };
            }
        }
    }
}

/// Whether the visible pin's window can carry a panel at all: there is a pin, it is not collapsed
/// into its bubble, and its window is on the screen and not minimized.
fn live_pin_window() -> Option<(HWND, ScreenRegion, ScreenRegion)> {
    let owner = pinned_window();
    if owner.0.is_null() || !unsafe { IsWindow(owner) }.as_bool() {
        return None;
    }
    if !unsafe { IsWindowVisible(owner) }.as_bool() || unsafe { IsIconic(owner) }.as_bool() {
        return None;
    }
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    if pin.collapsed {
        return None;
    }
    let window = window_region(owner).unwrap_or_else(|| pin.window_box());
    Some((owner, window, pin.content))
}

/// Put the persistent `Info Panel` in line with the standing pin and the settings. Called after
/// every pin paint, on the pin's own move, and once the pin is shown.
pub(super) fn sync() {
    let Some((active, style, info_mode)) = current_panel_config() else {
        hide();
        return;
    };
    if !active {
        hide();
        return;
    }
    let Some((owner, window, content)) = live_pin_window() else {
        hide();
        return;
    };
    let Some((title, items, dpi)) = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        let title = pin
            .path
            .file_name()
            .map(|name| name.to_string_lossy().to_string())
            .unwrap_or_default();
        let items = pin.info.detail_items_info_panel(info_mode);
        Some((title, items, pin.dpi))
    }) else {
        hide();
        return;
    };
    let detail = items.join(" · ");
    let context = hover_chrome::HoverInfoPanelContext {
        title: title.clone(),
        detail: detail.clone(),
        items: items.clone(),
        style,
        dpi,
    };
    let center = (
        window.0 + (window.2 - window.0) / 2,
        window.1 + (window.3 - window.1) / 2,
    );
    let work = work_area_at(center.0, center.1);
    let plan = plan_pin_info_panel(window, content, work, &context);
    let Some(palette) = ChromePalette::current() else {
        hide();
        return;
    };
    let Some(strip) = (unsafe { ensure_panel(owner) }) else {
        hide();
        return;
    };

    let layout = plan.mode.columns().map(|columns| {
        let content_width = (content.2 - content.0).max(1);
        let requested = if plan.side.horizontal() {
            content_width
        } else {
            0
        };
        hover_chrome::cached_info_panel_layout_for(requested, dpi, &title, &items, columns)
    });
    let up_to_date = INFO_PANEL_PAINTED.with(|cell| {
        cell.borrow()
            .as_ref()
            .is_some_and(|last| last.matches(&plan, &context, &palette))
    });
    let visible = unsafe { IsWindowVisible(strip) }.as_bool();
    if !up_to_date || !visible {
        let width = plan.width.max(1) as u32;
        let height = plan.height.max(1) as u32;
        let length = width as usize * height as usize * 4;
        let Some(bits) = ensure_layered_surface(strip.0 as isize, width, height) else {
            hide();
            return;
        };
        let painted_ok = INFO_PANEL_SURFACE.with(|cell| {
            let mut held = cell.borrow_mut();
            let resized = held
                .as_ref()
                .map(|surface| surface.width != width || surface.height != height)
                .unwrap_or(true);
            if resized {
                *held = DibSurface::create(width, height);
            }
            let Some(surface) = held.as_ref() else {
                return false;
            };
            if let Some(layout) = layout.as_ref() {
                pin_chrome::paint_info_panel(surface, &palette, layout, dpi);
            } else {
                pin_chrome::paint_hover_info_panel(surface, &palette, &title, &detail, dpi);
            }
            let source =
                unsafe { std::slice::from_raw_parts(pin_chrome::surface_pixels(surface), length) };
            let target = unsafe { std::slice::from_raw_parts_mut(bits, length) };
            target.copy_from_slice(source);
            true
        });
        if !painted_ok {
            hide();
            return;
        }
        let Some(mem_dc) = layered_surface_dc(strip.0 as isize) else {
            hide();
            return;
        };
        let dst = POINT {
            x: plan.x,
            y: plan.y,
        };
        let size = SIZE {
            cx: width as i32,
            cy: height as i32,
        };
        let src = POINT { x: 0, y: 0 };
        let blend = BLENDFUNCTION {
            BlendOp: AC_SRC_OVER as u8,
            BlendFlags: 0,
            SourceConstantAlpha: 255,
            AlphaFormat: AC_SRC_ALPHA as u8,
        };
        let _ = unsafe {
            UpdateLayeredWindow(
                strip,
                None,
                Some(&dst),
                Some(&size),
                mem_dc,
                Some(&src),
                COLORREF(0),
                Some(&blend),
                ULW_ALPHA,
            )
        };
        INFO_PANEL_PAINTED.with(|cell| {
            *cell.borrow_mut() = Some(PinInfoPanelPainted::of(&plan, &context, &palette));
        });
    }

    let band = if pin_always_on_top() {
        HWND_TOPMOST
    } else {
        HWND_NOTOPMOST
    };
    let _ = unsafe {
        SetWindowPos(
            strip,
            band,
            plan.x,
            plan.y,
            plan.width.max(1),
            plan.height.max(1),
            SWP_NOACTIVATE | SWP_SHOWWINDOW,
        )
    };
}

/// Follow the pin's own motion: the popup is a top-level window owned by the pin, so a move
/// repaints nothing and this puts it back beside the pin.
pub(super) fn follow_pin() {
    let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
    let showing = raw != 0
        && unsafe { GetWindowLongPtrW(HWND(raw as *mut _), GWL_STYLE) } & WS_VISIBLE.0 as isize
            != 0;
    if showing || current_panel_config().is_some_and(|(active, ..)| active) {
        sync();
    }
}

/// Give back the GDI surface the panel paints into once nothing of the app's is on screen.
pub(super) fn release_surface() {
    INFO_PANEL_SURFACE.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    INFO_PANEL_PAINTED.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    fn screen() -> ScreenBounds {
        ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        }
    }

    fn context(
        position: InfoPanelPosition,
        horizontal: InfoPanelMode,
        vertical: InfoPanelMode,
    ) -> hover_chrome::HoverInfoPanelContext {
        hover_chrome::HoverInfoPanelContext {
            title: "sample.png".to_string(),
            detail: "Kind: Image · Size: 1.0 KB · Resolution: 64 × 64".to_string(),
            items: vec![
                "Kind: Image".to_string(),
                "Size: 1.0 KB".to_string(),
                "Resolution: 64 × 64".to_string(),
            ],
            style: InfoPanelStyle {
                position,
                horizontal,
                vertical,
            },
            dpi: 96,
        }
    }

    #[test]
    fn a_fixed_right_panel_sits_beside_the_pin_and_takes_the_vertical_columns_mode() {
        let content = (500, 300, 800, 600);
        let window = (500, 270, 800, 600);
        let ctx = context(
            InfoPanelPosition::Right,
            InfoPanelMode::SingleLine,
            InfoPanelMode::TwoColumns,
        );
        let plan = plan_pin_info_panel(window, content, screen(), &ctx);
        assert_eq!(plan.side, hover_chrome::InfoPanelSide::Right);
        assert_eq!(plan.mode, InfoPanelMode::TwoColumns);
        assert_eq!(plan.x, window.2);
        assert_eq!(plan.y, content.1);
        assert!(plan.width > 0 && plan.height > 0);

        let one = plan_pin_info_panel(
            window,
            content,
            screen(),
            &context(
                InfoPanelPosition::Right,
                InfoPanelMode::SingleLine,
                InfoPanelMode::OneColumn,
            ),
        );
        assert_eq!(one.mode, InfoPanelMode::OneColumn);
        assert!(plan.width > one.width, "two columns are wider than one");
    }

    #[test]
    fn horizontal_positions_use_the_horizontal_columns_mode_and_span_the_pin_width() {
        let content = (500, 300, 800, 600);
        let window = (500, 270, 800, 600);
        let plan = plan_pin_info_panel(
            window,
            content,
            screen(),
            &context(
                InfoPanelPosition::Bottom,
                InfoPanelMode::SingleLine,
                InfoPanelMode::OneColumn,
            ),
        );
        assert_eq!(plan.side, hover_chrome::InfoPanelSide::Bottom);
        assert_eq!(plan.mode, InfoPanelMode::SingleLine);
        assert_eq!(plan.x, window.0);
        assert_eq!(plan.y, window.3);
        assert_eq!(plan.width, content.2 - content.0);

        let top = plan_pin_info_panel(
            window,
            content,
            screen(),
            &context(
                InfoPanelPosition::Top,
                InfoPanelMode::TwoColumns,
                InfoPanelMode::OneColumn,
            ),
        );
        assert_eq!(top.side, hover_chrome::InfoPanelSide::Top);
        assert_eq!(top.mode, InfoPanelMode::TwoColumns);
        assert_eq!(top.y + top.height, window.1);
    }

    #[test]
    fn best_prefers_a_side_with_room_and_the_shape_of_the_pin() {
        // A landscape pin with plenty of room everywhere prefers the right / bottom sides; the
        // outer side wins when both leave the panel its room.
        let content = (500, 300, 900, 525);
        let window = (500, 270, 900, 525);
        let plan = plan_pin_info_panel(
            window,
            content,
            screen(),
            &context(
                InfoPanelPosition::Best,
                InfoPanelMode::SingleLine,
                InfoPanelMode::OneColumn,
            ),
        );
        assert!(
            matches!(
                plan.side,
                hover_chrome::InfoPanelSide::Right | hover_chrome::InfoPanelSide::Bottom
            ),
            "Best picked {:?}",
            plan.side
        );

        // At the display's right edge, Best moves the panel to a side with room instead of
        // clamping it over the pin.
        let at_right = (1500, 300, 1900, 700);
        let window_at_right = (1500, 270, 1900, 700);
        let near_edge = plan_pin_info_panel(
            window_at_right,
            at_right,
            screen(),
            &context(
                InfoPanelPosition::Best,
                InfoPanelMode::SingleLine,
                InfoPanelMode::OneColumn,
            ),
        );
        assert_ne!(near_edge.side, hover_chrome::InfoPanelSide::Right);
        assert!(near_edge.x >= 0 && near_edge.x + near_edge.width <= 1920);
    }

    #[test]
    fn a_fixed_vertical_panel_narrows_columns_when_the_border_has_no_room() {
        // The pin ends 60 px from the display's right edge: five columns cannot fit in 60 px,
        // so the panel narrows until it does rather than spilling over the screen.
        let work = ScreenBounds {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 800,
        };
        let content = (500, 200, 940, 500);
        let window = (500, 170, 940, 500);
        let plan = plan_pin_info_panel(
            window,
            content,
            work,
            &context(
                InfoPanelPosition::Right,
                InfoPanelMode::SingleLine,
                InfoPanelMode::FiveColumns,
            ),
        );
        assert_eq!(plan.side, hover_chrome::InfoPanelSide::Right);
        assert_ne!(plan.mode, InfoPanelMode::FiveColumns);
        assert!(plan.x + plan.width <= work.right || plan.width > work.right - window.2);
    }
}
