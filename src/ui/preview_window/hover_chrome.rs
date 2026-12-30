//! Hover chrome strip: small layered window painted above the hover's media.
//!
//! WHY its own window: hover media can be the layered preview window, the hover film host,
//! or the webview browser window; one strip above all three keeps chrome in one place. Painted
//! by `pin_chrome::{paint_hover_chrome, paint_info_panel, paint_hover_info_panel}` with the pin
//! caption palette/layout and no command buttons. XREF: `pin_chrome_strips` for pin captions.
//!
//! Modes (`HoverChromeBar`, default `None`):
//! - `ChromeBar`: opaque bar above the preview; `apply_bar_layout` scales media into the box
//!   left below it so the bar never overlaps file pixels.
//! - `ChromeBarTransparent`: same bar translucent over the preview, layout unchanged;
//!   transparency from `hover_chrome_transparency` (0 solid .. 100 hidden).
//! - `InfoPanel`: themed panel with file name and captioned facts beside/around the preview.
//!   `Position` picks the side; `Best` via `resolve_info_panel` (`preserved`, area, aspect
//!   match, outer rank). `Columns` gives `InfoPanelStyle::{horizontal, vertical}` modes;
//!   `apply_info_panel_layout` reserves its room so the preview scales into what is left.
//! - `None`: no chrome (default).
//!
//! `sync` follows the visible media window (`visible_media_rect` priority: hover film host,
//! webview browser, preview window). Pinning takes chrome down, except a persisted `Info Panel`
//! stands in until the pin's own panel is on screen (`hand_over_to_pin`/`finish_handover`).

use super::*;
use crate::config::config::{HoverChromeBar, InfoPanelMode, InfoPanelPosition, InfoPanelStyle};
use crate::text::pin_chrome::{self, ChromePalette};
use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
use std::sync::Mutex;
use windows::core::w;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

/// Side an info panel was placed on; horizontal sides (`Top`/`Bottom`) use the `Info Panel ->
/// Columns -> Horizontal` mode, vertical sides (`Left`/`Right`) the `Vertical` mode.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum InfoPanelSide {
    Top,
    Bottom,
    Left,
    Right,
}

impl InfoPanelSide {
    pub(super) fn horizontal(self) -> bool {
        matches!(self, Self::Top | Self::Bottom)
    }

    /// Preference rank for `Best`: outer side first per axis (`Right` > `Left`,
    /// `Bottom` > `Top`), so a panel with room on both sides takes right/bottom.
    pub(super) fn rank(self) -> u8 {
        match self {
            Self::Right => 4,
            Self::Left => 3,
            Self::Bottom => 2,
            Self::Top => 1,
        }
    }
}

/// Inputs the info panel lays itself out from; captured with the chrome state so a pending
/// load following the pointer can re-run `apply_info_panel_layout` without file or CONFIG reads.
#[derive(Clone)]
pub(super) struct HoverInfoPanelContext {
    pub(super) title: String,
    pub(super) detail: String,
    pub(super) items: Vec<String>,
    pub(super) style: InfoPanelStyle,
    pub(super) dpi: u32,
}

/// One hover's captured chrome inputs: title, facts for its verbosity, and chrome style/settings.
#[derive(Clone)]
struct HoverChromeState {
    title: String,
    detail: String,
    /// Facts one per item for info-panel columns (captioned, e.g. `Kind: Image`); `detail` is
    /// the ` · `-joined string for the bar (bare values) or InfoPanel (these items).
    items: Vec<String>,
    style: HoverChromeBar,
    info_panel: InfoPanelStyle,
    /// Side `apply_info_panel_layout` resolved for this hover; `sync` paints the panel there.
    panel_side: Option<InfoPanelSide>,
    /// Arrangement `apply_info_panel_layout` settled on for `panel_side`: configured mode, or
    /// fewer columns (down to `OneColumn`) on a narrow fixed vertical border; `sync` paints what
    /// it reserved. Never `SingleLine` unless configured.
    panel_mode: Option<InfoPanelMode>,
    /// UNIT: percent 0..=100 (0 solid, 100 hidden); `prepare` clamps `hover_chrome_transparency`.
    transparency: u32,
    dpi: u32,
}

static HOVER_CHROME_STATE: Mutex<Option<HoverChromeState>> = Mutex::new(None);
static HOVER_CHROME_HWND: AtomicIsize = AtomicIsize::new(0);
/// True while the strip on screen is a hover `Info Panel` kept as a stand-in during a pin
/// take-up until the pin's own panel is painted (`hand_over_to_pin`).
static INFO_PANEL_HANDOVER: AtomicBool = AtomicBool::new(false);

thread_local! {
    /// GDI surface the hover chrome (bar or info panel) is painted into, kept between hovers.
    static HOVER_CHROME_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// Snapshot of the strip's last paint inputs; `sync` repaints only when they differ or the
    /// strip is hidden, so an animated hover does not re-measure its chrome every frame.
    static HOVER_CHROME_PAINTED: RefCell<Option<HoverChromePainted>> = const { RefCell::new(None) };
    /// Single-slot cache of `(InfoPanelLayoutKey, InfoPanelLayout)`; avoids re-measuring every
    /// panel line per frame on an animated hover or per candidate side.
    static INFO_PANEL_LAYOUT: RefCell<Option<(InfoPanelLayoutKey, pin_chrome::InfoPanelLayout)>> =
        const { RefCell::new(None) };
    /// Single-slot cache of `(SingleLineWidthKey, natural width px)` for a single-line panel.
    static INFO_PANEL_SINGLE_LINE: RefCell<Option<(SingleLineWidthKey, i32)>> =
        const { RefCell::new(None) };
}

#[derive(PartialEq, Eq)]
struct SingleLineWidthKey {
    title: String,
    detail: String,
    dpi: u32,
}

/// Natural single-line info-panel width (`pin_chrome::hover_bar_natural_width`), cached in one
/// slot by `(title, detail, dpi)` so an animated hover does not ask GDI per frame.
fn cached_single_line_width(title: &str, detail: &str, dpi: u32) -> i32 {
    let key = SingleLineWidthKey {
        title: title.to_string(),
        detail: detail.to_string(),
        dpi,
    };
    INFO_PANEL_SINGLE_LINE.with(|cell| {
        let mut held = cell.borrow_mut();
        if let Some((cached, width)) = held.as_ref() {
            if *cached == key {
                return *width;
            }
        }
        let width = pin_chrome::hover_bar_natural_width(title, detail, dpi);
        *held = Some((key, width));
        width
    })
}

#[derive(PartialEq, Eq)]
struct InfoPanelLayoutKey {
    requested_width: i32,
    dpi: u32,
    columns: usize,
    title: String,
    items: Vec<String>,
}

/// Columns info-panel layout, cached in one slot (`InfoPanelLayoutKey`: requested_width, dpi,
/// columns, title, items) so a playing hover does not ask GDI per frame and repeated candidate-
/// side measurements hit the cache. `requested_width == 0` = natural width; `> 0` = wrap px.
pub(super) fn cached_info_panel_layout_for(
    requested_width: i32,
    dpi: u32,
    title: &str,
    items: &[String],
    columns: usize,
) -> pin_chrome::InfoPanelLayout {
    let key = InfoPanelLayoutKey {
        requested_width,
        dpi,
        columns,
        title: title.to_string(),
        items: items.to_vec(),
    };
    INFO_PANEL_LAYOUT.with(|cell| {
        let mut held = cell.borrow_mut();
        if let Some((cached, layout)) = held.as_ref() {
            if *cached == key {
                return layout.clone();
            }
        }
        let layout = pin_chrome::info_panel_layout(requested_width, dpi, title, items, columns);
        *held = Some((key, layout.clone()));
        layout
    })
}

/// Columns info-panel layout for `state` at `requested_width`/`columns`.
fn cached_info_panel_layout(
    requested_width: i32,
    state: &HoverChromeState,
    columns: usize,
) -> pin_chrome::InfoPanelLayout {
    cached_info_panel_layout_for(
        requested_width,
        state.dpi,
        &state.title,
        &state.items,
        columns,
    )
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
    info_panel: InfoPanelStyle,
    panel_side: Option<InfoPanelSide>,
    panel_mode: Option<InfoPanelMode>,
    background: [u8; 3],
    foreground: [u8; 3],
    accent: [u8; 3],
    number: [u8; 3],
    value: [u8; 3],
    blue: [u8; 3],
    caption: [u8; 3],
    dark: bool,
}

impl HoverChromePainted {
    #[allow(clippy::too_many_arguments)]
    fn of(
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        state: &HoverChromeState,
        panel_side: Option<InfoPanelSide>,
        panel_mode: Option<InfoPanelMode>,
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
            info_panel: state.info_panel,
            panel_side,
            panel_mode,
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
        rect: (i32, i32, i32, i32),
        state: &HoverChromeState,
        panel_side: Option<InfoPanelSide>,
        panel_mode: Option<InfoPanelMode>,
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
            && self.info_panel == state.info_panel
            && self.panel_side == panel_side
            && self.panel_mode == panel_mode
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

/// Height in px of the hover chrome bar at `dpi` (`pinned_caption_height(dpi, None)`, min 1).
pub(super) fn bar_height(dpi: u32) -> i32 {
    pinned_caption_height(dpi, None).max(1)
}

/// Clear `INFO_PANEL_HANDOVER`, forget the captured `HoverChromeState`, and hide the strip.
pub(super) fn clear() {
    INFO_PANEL_HANDOVER.store(false, Ordering::SeqCst);
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = None;
    }
    unsafe { hide_strip() };
}

/// Whether `style` is an `Info Panel` the pin keeps in Pin Mode: `style == InfoPanel`,
/// `persist` = `Information -> Info Panel -> Persist in Pin Mode`, `bar` = configured chrome bar
/// (must also be `InfoPanel`; the tray row sets it).
fn is_persisted_info_panel(style: HoverChromeBar, persist: bool, bar: HoverChromeBar) -> bool {
    style == HoverChromeBar::InfoPanel && persist && bar == HoverChromeBar::InfoPanel
}

/// Whether the captured hover panel is one the pin keeps in Pin Mode (`is_persisted_info_panel`).
fn pin_keeps_this_info_panel(state: &HoverChromeState) -> bool {
    CONFIG.lock().ok().is_some_and(|config| {
        is_persisted_info_panel(
            state.style,
            config.hover_info_panel_persist_in_pin_mode,
            config.hover_chrome_bar,
        )
    })
}

/// Whether `HOVER_CHROME_HWND` names a live, visible window.
fn strip_is_on_screen() -> bool {
    let raw = HOVER_CHROME_HWND.load(Ordering::SeqCst);
    if raw == 0 {
        return false;
    }
    unsafe {
        let hwnd = HWND(raw as *mut _);
        IsWindow(hwnd).as_bool() && IsWindowVisible(hwnd).as_bool()
    }
}

/// Hand a persisted hover `Info Panel` over to the pin being taken up.
/// CONTRACT: persisted panel (`pin_keeps_this_info_panel`) + `strip_is_on_screen()` -> set
/// `INFO_PANEL_HANDOVER` and keep the strip as a stand-in; else `clear()`.
/// WHY: avoids the desktop showing through the panel's place until `pin_info_panel::sync` has
/// shown the pin's own panel and calls `finish_handover`.
pub(super) fn hand_over_to_pin() {
    let handover = HOVER_CHROME_STATE
        .lock()
        .ok()
        .is_some_and(|held| held.as_ref().is_some_and(pin_keeps_this_info_panel));
    if handover && strip_is_on_screen() {
        INFO_PANEL_HANDOVER.store(true, Ordering::SeqCst);
        return;
    }
    clear();
}

/// Whether a pending handover keeps the hover strip on screen: `pending && still_wanted &&
/// pin_up_or_taking_up` (hover panel still persisted; a pin is up or being taken up).
fn handover_waits_for_the_pin_panel(
    pending: bool,
    still_wanted: bool,
    pin_up_or_taking_up: bool,
) -> bool {
    pending && still_wanted && pin_up_or_taking_up
}

/// Pin's own persistent panel is on screen: release the hover stand-in (`INFO_PANEL_HANDOVER` -> `clear()`).
pub(super) fn finish_handover() {
    if INFO_PANEL_HANDOVER.swap(false, Ordering::SeqCst) {
        clear();
    }
}

/// Hide hover chrome with the hover; skipped while `INFO_PANEL_HANDOVER` holds the stand-in.
pub(super) fn dismiss_hover() {
    if INFO_PANEL_HANDOVER.load(Ordering::SeqCst) {
        return;
    }
    clear();
}

/// Hide the strip from a non-owner thread (`src/ui/preview_window/requests.rs::show_preview` ->
/// `hide_hover_chrome` on the hook thread): clears state and posts `ShowWindowAsync(SW_HIDE)`;
/// skipped during `INFO_PANEL_HANDOVER`.
pub(super) fn hide_from_any_thread() {
    if INFO_PANEL_HANDOVER.load(Ordering::SeqCst) {
        return;
    }
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = None;
    }
    let hwnd = HOVER_CHROME_HWND.load(Ordering::SeqCst);
    if hwnd != 0 {
        let _ = unsafe { ShowWindowAsync(HWND(hwnd as *mut _), SW_HIDE) };
    }
}

/// Capture this hover's chrome inputs into `HOVER_CHROME_STATE`; returns the `InfoPanel`
/// layout context when the hover wears one.
/// CONTRACT: `None` style stores empty detail/items; `InfoPanel` stores `info_panel_facts_in`
/// (items + joined detail); other styles store `detail_in_hover` only; transparency clamped
/// `<= 100`. Called on the preview loop (`src/ui/preview_window/event_loop.rs::run_preview_window`)
/// so `sync` paints from state; the context lets a pending load re-run `apply_info_panel_layout`
/// (`src/ui/preview_window/load_dispatch.rs::PendingLoad::follow_pointer`).
pub(super) fn prepare(path: &Path, hover: &HoverFacts, dpi: u32) -> Option<HoverInfoPanelContext> {
    INFO_PANEL_HANDOVER.store(false, Ordering::SeqCst);
    let title = path
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default();
    let style = hover.hover_chrome_bar;
    let info_panel = hover.hover_info_panel;
    let (detail, items) = if style == HoverChromeBar::None {
        (String::new(), Vec::new())
    } else {
        let info = pin_info::capture_hover_info(path, hover, hover.hover_info_mode);
        if style == HoverChromeBar::InfoPanel {
            let (items, detail) = info.info_panel_facts_in(hover.hover_info_mode);
            (detail, items)
        } else {
            let detail = info.detail_in_hover(hover.hover_info_mode);
            (detail, Vec::new())
        }
    };
    let context = (style == HoverChromeBar::InfoPanel).then(|| HoverInfoPanelContext {
        title: title.clone(),
        detail: detail.clone(),
        items: items.clone(),
        style: info_panel,
        dpi,
    });
    let state = HoverChromeState {
        title,
        detail,
        items,
        style,
        info_panel,
        panel_side: None,
        panel_mode: None,
        transparency: hover.hover_chrome_transparency.min(100),
        dpi,
    };
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = Some(state);
    }
    context
}

/// Fit a planned layout around the opaque `ChromeBar`: reserve the top `bar_height(dpi)` rows
/// and scale the preview into the rest.
/// CONTRACT: no-op unless `style == ChromeBar`, `preview_w > 0`, `preview_h > bar + 1`. Keeps
/// aspect (`available_h / old_h` clamped `0..=1`), never grows, centres horizontally, moves
/// down by `bar`, shrinks `max_width`/`max_height` to `media_w`/`media_h`. Other styles
/// (including `ChromeBarTransparent`, which overlaps the preview) return `layout` unchanged.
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

/// Candidate panel placement: preview box left after reserving the panel strip + panel's box.
#[derive(Clone, Copy)]
#[cfg_attr(not(test), allow(dead_code))]
struct InfoPanelCandidate {
    side: InfoPanelSide,
    /// Panel arrangement actually used on this side; fewer columns than configured on a fixed
    /// vertical side whose border was too narrow (`plan_fixed_vertical_info_panel_side`).
    mode: InfoPanelMode,
    layout: PreviewLayout,
    panel_x: i32,
    panel_y: i32,
    panel_w: i32,
    panel_h: i32,
    /// True when preview size/position equal `base`; beats everything in `better_than`.
    preserved: bool,
}

impl InfoPanelCandidate {
    fn area(&self) -> i64 {
        self.layout.preview_w as i64 * self.layout.preview_h as i64
    }

    /// Shape match: portrait/square (`preview_h >= preview_w`) prefers Left/Right, landscape Top/Bottom.
    fn matches_aspect(&self, base: PreviewLayout) -> bool {
        let portrait = base.preview_h >= base.preview_w;
        if portrait {
            !self.side.horizontal()
        } else {
            self.side.horizontal()
        }
    }

    /// Better candidate order (tuple compare): `preserved`, preview `area`, `matches_aspect`,
    /// then `side.rank()` (outer side first: `Right` > `Left`, `Bottom` > `Top`).
    fn better_than(&self, other: &Self, base: PreviewLayout) -> bool {
        (
            self.preserved,
            self.area(),
            self.matches_aspect(base),
            self.side.rank(),
        ) > (
            other.preserved,
            other.area(),
            other.matches_aspect(base),
            other.side.rank(),
        )
    }
}

/// Clamp to `low..=high`; returns `low` if `high < low` (unlike `i32::clamp`, which panics).
pub(super) fn clamp_axis(value: i32, low: i32, high: i32) -> i32 {
    if high < low {
        low
    } else {
        value.clamp(low, high)
    }
}

/// Display box left for the preview after the panel's strip is taken off `side`.
fn available_box(
    bounds: ScreenBounds,
    side: InfoPanelSide,
    panel_w: i32,
    panel_h: i32,
) -> ScreenBounds {
    match side {
        InfoPanelSide::Right => ScreenBounds {
            right: bounds.right - panel_w,
            ..bounds
        },
        InfoPanelSide::Left => ScreenBounds {
            left: bounds.left + panel_w,
            ..bounds
        },
        InfoPanelSide::Bottom => ScreenBounds {
            bottom: bounds.bottom - panel_h,
            ..bounds
        },
        InfoPanelSide::Top => ScreenBounds {
            top: bounds.top + panel_h,
            ..bounds
        },
    }
}

/// Configured mode for `side`: `Top`/`Bottom` read `style.horizontal`, `Left`/`Right` `style.vertical`.
pub(super) fn side_mode(side: InfoPanelSide, context: &HoverInfoPanelContext) -> InfoPanelMode {
    if side.horizontal() {
        context.style.horizontal
    } else {
        context.style.vertical
    }
}

/// Mode for `columns`, clamped to 1..=5 (`0` -> `OneColumn`, `> 5` -> `FiveColumns`).
pub(super) fn mode_with_columns(columns: usize) -> InfoPanelMode {
    match columns.clamp(1, 5) {
        1 => InfoPanelMode::OneColumn,
        2 => InfoPanelMode::TwoColumns,
        3 => InfoPanelMode::ThreeColumns,
        4 => InfoPanelMode::FourColumns,
        _ => InfoPanelMode::FiveColumns,
    }
}

/// Panel `(width, height)` in px on `side` at its configured mode: horizontal panels span
/// `preview_w`; vertical columns use natural width, vertical single-line clamps to `max_width`.
fn info_panel_size(
    side: InfoPanelSide,
    preview_w: i32,
    max_width: i32,
    context: &HoverInfoPanelContext,
) -> (i32, i32) {
    info_panel_size_for_mode(
        side,
        preview_w,
        max_width,
        context,
        side_mode(side, context),
    )
}

/// Panel `(width, height)` in px on `side` at explicit `mode`.
/// CONTRACT: columns mode requests wrap width `preview_w.max(1)` horizontally and `0` (natural
/// width) vertically; single-line is `(preview_w.max(1), bar_height)` horizontally and
/// `(min(natural, max_width.max(1)), bar_height)` vertically; both dimensions `>= 1`.
pub(super) fn info_panel_size_for_mode(
    side: InfoPanelSide,
    preview_w: i32,
    max_width: i32,
    context: &HoverInfoPanelContext,
    mode: InfoPanelMode,
) -> (i32, i32) {
    let horizontal = side.horizontal();
    match mode.columns() {
        Some(columns) => {
            let requested = if horizontal { preview_w.max(1) } else { 0 };
            let layout = cached_info_panel_layout_for(
                requested,
                context.dpi,
                &context.title,
                &context.items,
                columns,
            );
            (layout.width.max(1), layout.height.max(1))
        }
        None => {
            let bar_h = bar_height(context.dpi).max(1);
            if horizontal {
                (preview_w.max(1), bar_h)
            } else {
                let natural =
                    cached_single_line_width(&context.title, &context.detail, context.dpi)
                        .min(max_width.max(1));
                (natural.max(1), bar_h)
            }
        }
    }
}

/// Plan one side: keep the preview in place if possible, else scale it down (never up) into
/// the room left after the panel strip, clamp inside the available box, set panel beside it.
fn plan_info_panel_side(
    base: PreviewLayout,
    bounds: ScreenBounds,
    context: &HoverInfoPanelContext,
    side: InfoPanelSide,
) -> InfoPanelCandidate {
    let base_w = base.preview_w.max(1) as i32;
    let base_h = base.preview_h.max(1) as i32;
    let max_width = bounds.width().max(1);
    let mut preview_w = base_w;
    // Horizontal panel width = preview width, so shrinking the preview re-wraps the panel;
    // three passes settle width/height, then the final measure below uses the settled width.
    for _ in 0..3 {
        let (panel_w, panel_h) = info_panel_size(side, preview_w, max_width, context);
        let avail = available_box(bounds, side, panel_w, panel_h);
        let avail_w = (avail.right - avail.left).max(1);
        let avail_h = (avail.bottom - avail.top).max(1);
        let scale = (avail_w as f64 / base_w as f64)
            .min(avail_h as f64 / base_h as f64)
            .min(1.0);
        preview_w = ((base_w as f64 * scale).round() as i32).clamp(1, avail_w);
    }
    let (panel_w, panel_h) = info_panel_size(side, preview_w, max_width, context);
    let avail = available_box(bounds, side, panel_w, panel_h);
    let avail_w = (avail.right - avail.left).max(1);
    let avail_h = (avail.bottom - avail.top).max(1);
    let scale = (avail_w as f64 / base_w as f64)
        .min(avail_h as f64 / base_h as f64)
        .min(1.0);
    let preview_w = ((base_w as f64 * scale).round() as i32).clamp(1, avail_w);
    let preview_h = ((base_h as f64 * scale).round() as i32).clamp(1, avail_h);

    let center_x = base.pos_x + base_w / 2;
    let center_y = base.pos_y + base_h / 2;
    let pos_x = clamp_axis(
        center_x - preview_w / 2,
        avail.left,
        avail.right - preview_w,
    );
    let pos_y = clamp_axis(
        center_y - preview_h / 2,
        avail.top,
        avail.bottom - preview_h,
    );
    let (panel_x, panel_y) = match side {
        InfoPanelSide::Right => (
            pos_x + preview_w,
            clamp_axis(pos_y, bounds.top, bounds.bottom - panel_h),
        ),
        InfoPanelSide::Left => (
            pos_x - panel_w,
            clamp_axis(pos_y, bounds.top, bounds.bottom - panel_h),
        ),
        InfoPanelSide::Bottom => (
            clamp_axis(pos_x, bounds.left, bounds.right - panel_w),
            pos_y + preview_h,
        ),
        InfoPanelSide::Top => (
            clamp_axis(pos_x, bounds.left, bounds.right - panel_w),
            pos_y - panel_h,
        ),
    };
    InfoPanelCandidate {
        side,
        mode: side_mode(side, context),
        layout: PreviewLayout {
            pos_x,
            pos_y,
            max_width: base.max_width.min(preview_w as u32),
            max_height: base.max_height.min(preview_h as u32),
            preview_w: preview_w as u32,
            preview_h: preview_h as u32,
        },
        panel_x,
        panel_y,
        panel_w,
        panel_h,
        preserved: preview_w == base_w
            && preview_h == base_h
            && pos_x == base.pos_x
            && pos_y == base.pos_y,
    }
}

/// Plan a fixed vertical side (`Left`/`Right`): narrow columns or shrink the preview to fit.
/// CONTRACT: `border_space` = room between preview's outer edge and display border. Fits
/// configured panel -> unchanged. Column modes narrow configured..=1 until `border_space >=
/// panel_w`. If still too wide, shrink preview from its panel-side edge (Right keeps `pos_x`,
/// Left keeps right edge), scaling height; if `max_preview_w < 1`, collapse to 1x1 hard against
/// the panel at the display edge. `preserved` false when size or place changed.
/// WHY: a preview pushed off its planned place can land over the pointer and blink.
fn plan_fixed_vertical_info_panel_side(
    base: PreviewLayout,
    bounds: ScreenBounds,
    context: &HoverInfoPanelContext,
    side: InfoPanelSide,
) -> InfoPanelCandidate {
    let base_w = base.preview_w.max(1) as i32;
    let base_h = base.preview_h.max(1) as i32;
    let max_width = bounds.width().max(1);
    let border_space = match side {
        InfoPanelSide::Right => bounds.right - (base.pos_x + base_w),
        InfoPanelSide::Left => base.pos_x - bounds.left,
        _ => 0,
    };

    let configured = side_mode(side, context);
    let (mode, panel_w, panel_h) = match configured.columns() {
        Some(configured_columns) => {
            let mut columns = configured_columns.clamp(1, 5);
            loop {
                let mode = mode_with_columns(columns);
                let (panel_w, panel_h) =
                    info_panel_size_for_mode(side, base_w, max_width, context, mode);
                if border_space >= panel_w || columns == 1 {
                    break (mode, panel_w, panel_h);
                }
                columns -= 1;
            }
        }
        None => {
            let (panel_w, panel_h) =
                info_panel_size_for_mode(side, base_w, max_width, context, configured);
            (configured, panel_w, panel_h)
        }
    };

    let (preview_w, preview_h, pos_x, pos_y) = if border_space >= panel_w {
        (base_w, base_h, base.pos_x, base.pos_y)
    } else {
        let max_preview_w = match side {
            InfoPanelSide::Right => bounds.right - panel_w - base.pos_x,
            InfoPanelSide::Left => base.pos_x + base_w - (bounds.left + panel_w),
            _ => base_w,
        };
        if max_preview_w >= base_w {
            (base_w, base_h, base.pos_x, base.pos_y)
        } else if max_preview_w >= 1 {
            let preview_w = max_preview_w;
            let scale = (preview_w as f64 / base_w as f64).min(1.0);
            let preview_h = ((base_h as f64 * scale).round() as i32).clamp(1, base_h);
            let pos_x = match side {
                InfoPanelSide::Left => base.pos_x + base_w - preview_w,
                _ => base.pos_x,
            };
            (preview_w, preview_h, pos_x, base.pos_y)
        } else {
            // Not even a sliver fits where the preview stood: 1x1 hard against the panel at the
            // display edge keeps the panel on-display beside it.
            let preview_w = 1;
            let pos_x = match side {
                InfoPanelSide::Left => bounds.left + panel_w,
                _ => bounds.right - panel_w - preview_w,
            };
            (preview_w, 1, pos_x, base.pos_y)
        }
    };

    let (panel_x, panel_y) = match side {
        InfoPanelSide::Right => (
            clamp_axis(pos_x + preview_w, bounds.left, bounds.right - panel_w),
            clamp_axis(pos_y, bounds.top, bounds.bottom - panel_h),
        ),
        InfoPanelSide::Left => (
            clamp_axis(pos_x - panel_w, bounds.left, bounds.right - panel_w),
            clamp_axis(pos_y, bounds.top, bounds.bottom - panel_h),
        ),
        _ => (pos_x, pos_y),
    };
    InfoPanelCandidate {
        side,
        mode,
        layout: PreviewLayout {
            pos_x,
            pos_y,
            max_width: base.max_width.min(preview_w as u32),
            max_height: base.max_height.min(preview_h as u32),
            preview_w: preview_w as u32,
            preview_h: preview_h as u32,
        },
        panel_x,
        panel_y,
        panel_w,
        panel_h,
        preserved: preview_w == base_w
            && preview_h == base_h
            && pos_x == base.pos_x
            && pos_y == base.pos_y,
    }
}

/// Pick the panel side: configured, or for `Best` the best candidate by `better_than`
/// (preserved, area, aspect match, outer rank). Fixed `Top`/`Bottom` use `plan_info_panel_side`;
/// fixed `Left`/`Right` use `plan_fixed_vertical_info_panel_side`; `Best` uses the former for
/// all four sides.
fn resolve_info_panel(
    base: PreviewLayout,
    bounds: ScreenBounds,
    context: &HoverInfoPanelContext,
) -> InfoPanelCandidate {
    let fixed = match context.style.position {
        InfoPanelPosition::Best => None,
        InfoPanelPosition::Top => Some(InfoPanelSide::Top),
        InfoPanelPosition::Bottom => Some(InfoPanelSide::Bottom),
        InfoPanelPosition::Left => Some(InfoPanelSide::Left),
        InfoPanelPosition::Right => Some(InfoPanelSide::Right),
    };
    if let Some(side) = fixed {
        if !side.horizontal() {
            return plan_fixed_vertical_info_panel_side(base, bounds, context, side);
        }
        return plan_info_panel_side(base, bounds, context, side);
    }
    let sides = [
        InfoPanelSide::Right,
        InfoPanelSide::Left,
        InfoPanelSide::Bottom,
        InfoPanelSide::Top,
    ];
    let mut best = plan_info_panel_side(base, bounds, context, sides[0]);
    for side in &sides[1..] {
        let candidate = plan_info_panel_side(base, bounds, context, *side);
        if candidate.better_than(&best, base) {
            best = candidate;
        }
    }
    best
}

/// Reserve the info panel's room in a hover's planned layout; returns the preview box, does
/// not paint. `panel` `None` -> unchanged. Stores chosen side/mode on `HOVER_CHROME_STATE`
/// when its style is `InfoPanel` and title/items/dpi match the context (`sync` paints against
/// those); mismatch leaves stored side/mode untouched.
pub(super) fn apply_info_panel_layout(
    layout: PreviewLayout,
    bounds: ScreenBounds,
    panel: Option<&HoverInfoPanelContext>,
) -> PreviewLayout {
    let Some(context) = panel else {
        return layout;
    };
    let candidate = resolve_info_panel(layout, bounds, context);
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        if let Some(state) = held.as_mut() {
            if state.style == HoverChromeBar::InfoPanel
                && state.title == context.title
                && state.items == context.items
                && state.dpi == context.dpi
            {
                state.panel_side = Some(candidate.side);
                state.panel_mode = Some(candidate.mode);
            }
        }
    }
    candidate.layout
}

/// Whether `style` is the opaque bar (`ChromeBar`): `src/ui/preview_window/layout.rs::hover_load_target`
/// then gives the loader the adjusted media box with `PreviewScale::FitToScreen` instead of re-scaling.
pub(super) fn is_opaque_bar(style: HoverChromeBar) -> bool {
    style == HoverChromeBar::ChromeBar
}

/// Paint and place the hover's chrome strip over the window the hover shows in.
/// ORDER: once per preview-loop tick near the end of `src/ui/preview_window/event_loop.rs::run_preview_window`.
/// Returns after hiding/clearing when pinned, `pin_window::pin_take_up_in_flight`,
/// `custom_preview::has_live_preview`, no state, `None` style, no `visible_media_rect`, media
/// `<= 1px`, `opacity == 0`, no `ChromePalette::current()`, or no strip. Repaints only when
/// `HoverChromePainted` differs or the strip is hidden, then re-asserts `HWND_TOPMOST`. While
/// `INFO_PANEL_HANDOVER`, keeps the strip only if `handover_waits_for_the_pin_panel`; else
/// `clear()`.
pub(super) unsafe fn sync() {
    if pinned() || pin_window::pin_take_up_in_flight() || custom_preview::has_live_preview() {
        if INFO_PANEL_HANDOVER.load(Ordering::SeqCst) {
            let still_wanted = HOVER_CHROME_STATE
                .lock()
                .ok()
                .is_some_and(|held| held.as_ref().is_some_and(pin_keeps_this_info_panel));
            if handover_waits_for_the_pin_panel(
                true,
                still_wanted,
                pinned() || pin_window::pin_take_up_in_flight(),
            ) {
                // Stand-in panel stays until the pin's own panel is shown; hiding now
                // would show desktop through the panel's place.
                return;
            }
            clear();
            return;
        }
        hide_strip();
        return;
    }
    if INFO_PANEL_HANDOVER.load(Ordering::SeqCst) {
        // The pin ended before its own panel stood: the stand-in goes with the hover.
        clear();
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
    let bounds = work_area_at(media_x + media_w / 2, media_y + media_h / 2);
    let mut panel_side: Option<InfoPanelSide> = None;
    let mut panel_mode: Option<InfoPanelMode> = None;
    let mut panel_layout: Option<pin_chrome::InfoPanelLayout> = None;
    let (width, height, x, y, opacity) = match state.style {
        HoverChromeBar::ChromeBar => (
            media_w.max(1),
            bar_h.max(1),
            media_x,
            media_y - bar_h,
            255u8,
        ),
        HoverChromeBar::ChromeBarTransparent => {
            let transparent = state.transparency.min(100);
            // UNIT: opacity 0..=255; transparency 0 -> 255, 100 -> 0 (later hidden).
            let opacity = (((100 - transparent) * 255 + 50) / 100).min(255) as u8;
            (media_w.max(1), bar_h.max(1), media_x, media_y, opacity)
        }
        HoverChromeBar::InfoPanel => {
            let context = HoverInfoPanelContext {
                title: state.title.clone(),
                detail: state.detail.clone(),
                items: state.items.clone(),
                style: state.info_panel,
                dpi: state.dpi,
            };
            // Fallback when the layout pass stored no side/mode: resolve from the media rect
            // and configured mode.
            let side = state.panel_side.unwrap_or_else(|| {
                let media = PreviewLayout {
                    pos_x: media_x,
                    pos_y: media_y,
                    max_width: media_w.max(1) as u32,
                    max_height: media_h.max(1) as u32,
                    preview_w: media_w.max(1) as u32,
                    preview_h: media_h.max(1) as u32,
                };
                resolve_info_panel(media, bounds, &context).side
            });
            let horizontal = side.horizontal();
            let mode = state.panel_mode.unwrap_or(if horizontal {
                state.info_panel.horizontal
            } else {
                state.info_panel.vertical
            });
            let (panel_w, panel_h, layout) = match mode.columns() {
                Some(columns) => {
                    let requested = if horizontal { media_w.max(1) } else { 0 };
                    let layout = cached_info_panel_layout(requested, &state, columns);
                    (layout.width.max(1), layout.height.max(1), Some(layout))
                }
                None => {
                    let width = if horizontal {
                        media_w.max(1)
                    } else {
                        cached_single_line_width(&state.title, &state.detail, state.dpi)
                            .min(bounds.width().max(1))
                            .max(1)
                    };
                    (width, bar_h.max(1), None)
                }
            };
            let panel_x = match side {
                InfoPanelSide::Right => media_x + media_w,
                InfoPanelSide::Left => media_x - panel_w,
                InfoPanelSide::Bottom | InfoPanelSide::Top => media_x,
            };
            let panel_y = match side {
                InfoPanelSide::Bottom => media_y + media_h,
                InfoPanelSide::Top => media_y - panel_h,
                InfoPanelSide::Left | InfoPanelSide::Right => media_y,
            };
            let panel_x = clamp_axis(panel_x, bounds.left, bounds.right - panel_w);
            let panel_y = clamp_axis(panel_y, bounds.top, bounds.bottom - panel_h);
            panel_side = Some(side);
            panel_mode = Some(mode);
            panel_layout = layout;
            (panel_w, panel_h, panel_x, panel_y, 255u8)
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
        cell.borrow().as_ref().is_some_and(|last| {
            last.matches(
                (x, y, width, height),
                &state,
                panel_side,
                panel_mode,
                opacity,
                &palette,
            )
        })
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
            if let Some(layout) = panel_layout.as_ref() {
                pin_chrome::paint_info_panel(surface, &palette, layout, state.dpi);
            } else if state.style == HoverChromeBar::InfoPanel {
                pin_chrome::paint_hover_info_panel(
                    surface,
                    &palette,
                    &state.title,
                    &state.detail,
                    state.dpi,
                );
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
            // SAFETY: both slices are `width_u * height_u * 4` bytes: `surface` has those dims
            // (recreated when it does not) and `bits` comes from `ensure_layered_surface` for them.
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
                x, y, width, height, &state, panel_side, panel_mode, opacity, &palette,
            ));
        });
    }

    // Topmost re-asserted every tick: the hover film host is its own topmost window and the
    // browser is raised by its process, so do not trust the order of a one-time show.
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

/// Hide the strip and clear `HOVER_CHROME_PAINTED` so the next hover paints afresh.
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

/// Client box `(x, y, width, height)` in screen px of the window the hover is showing in.
/// ORDER: hover film host, then webview host (`showing_hwnd` + `showing_path`), then
/// `PREVIEW_HWND`; each must be live, visible and non-empty.
/// GOTCHA: preview-window branch returns `None` when `CURRENT_MEDIA` has no entry or its kind
/// is `Loading`/`Unplayable` (`sync` then hides the strip).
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
            // No `CURRENT_MEDIA` entry (lock OK, slot None) or a Loading/Unplayable kind means
            // no media pixels to sit on: `?`/branch returns None and `sync` hides the strip.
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

/// Client area `(x, y, width, height)` in screen px; `None` if `GetClientRect` fails or is empty.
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

/// Layered strip window `RustHoverPreviewHoverChrome`, created on first need and reused while
/// `IsWindow` holds; class registered once.
/// GOTCHA: `WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW |
/// WS_EX_TOPMOST`: click-through, non-activating, out of taskbar/Alt+Tab, kept topmost.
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

/// Drop the hover chrome's cached state once nothing of the app is on screen (see
/// `release_idle_surfaces`): surface, painted snapshot, info-panel layout and single-line
/// width caches. `try_borrow_mut` skips a borrowed cell.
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
    INFO_PANEL_LAYOUT.with(|cell| {
        if let Ok(mut held) = cell.try_borrow_mut() {
            *held = None;
        }
    });
    INFO_PANEL_SINGLE_LINE.with(|cell| {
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

    fn panel_context(
        position: InfoPanelPosition,
        horizontal: crate::config::config::InfoPanelMode,
        vertical: crate::config::config::InfoPanelMode,
    ) -> HoverInfoPanelContext {
        HoverInfoPanelContext {
            title: "sample.png".to_string(),
            detail: "Kind: Image · Size: 6.0 MB · Resolution: 1920 × 1080".to_string(),
            items: vec![
                "Kind: Image".to_string(),
                "Size: 6.0 MB".to_string(),
                "Resolution: 1920 × 1080".to_string(),
            ],
            style: InfoPanelStyle {
                position,
                horizontal,
                vertical,
            },
            dpi: 96,
        }
    }

    fn screen() -> ScreenBounds {
        ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        }
    }

    fn preview(pos_x: i32, pos_y: i32, width: u32, height: u32) -> PreviewLayout {
        PreviewLayout {
            pos_x,
            pos_y,
            max_width: width,
            max_height: height,
            preview_w: width,
            preview_h: height,
        }
    }

    /// Portrait preview filling display height: room on both sides puts the panel Right.
    #[test]
    fn best_position_puts_a_vertical_previews_panel_on_the_right_when_there_is_room() {
        use crate::config::config::InfoPanelMode;
        let base = preview(800, 0, 300, 1080);
        let context = panel_context(
            InfoPanelPosition::Best,
            InfoPanelMode::SingleLine,
            InfoPanelMode::OneColumn,
        );
        let candidate = resolve_info_panel(base, screen(), &context);
        assert_eq!(candidate.side, InfoPanelSide::Right);
        assert!(
            candidate.preserved,
            "the preview keeps its full size and place"
        );
        assert_eq!(candidate.layout.preview_w, 300);
        assert_eq!(candidate.layout.preview_h, 1080);
        assert_eq!(candidate.panel_x, candidate.layout.pos_x + 300);
        assert!(candidate.panel_x + candidate.panel_w <= 1920);
        assert!(candidate.panel_y + candidate.panel_h <= 1080);
    }

    /// Preview already at the right edge: Best falls back to Left instead of moving preview.
    #[test]
    fn best_position_falls_back_to_the_left_when_the_right_has_no_room() {
        use crate::config::config::InfoPanelMode;
        let base = preview(1600, 0, 300, 1080);
        let context = panel_context(
            InfoPanelPosition::Best,
            InfoPanelMode::SingleLine,
            InfoPanelMode::OneColumn,
        );
        let candidate = resolve_info_panel(base, screen(), &context);
        assert_eq!(candidate.side, InfoPanelSide::Left);
        assert!(candidate.preserved);
        assert_eq!(
            candidate.panel_x,
            candidate.layout.pos_x - candidate.panel_w
        );
        assert!(candidate.panel_x >= 0);
    }

    /// Landscape preview spanning display width: room above/below puts the panel Bottom.
    #[test]
    fn best_position_puts_a_landscape_previews_panel_below_when_there_is_room() {
        use crate::config::config::InfoPanelMode;
        let base = preview(0, 140, 1920, 800);
        let context = panel_context(
            InfoPanelPosition::Best,
            InfoPanelMode::SingleLine,
            InfoPanelMode::OneColumn,
        );
        let candidate = resolve_info_panel(base, screen(), &context);
        assert_eq!(candidate.side, InfoPanelSide::Bottom);
        assert!(candidate.preserved);
        assert_eq!(candidate.layout.preview_w, 1920);
        assert_eq!(candidate.layout.preview_h, 800);
        assert_eq!(candidate.panel_y, candidate.layout.pos_y + 800);
        assert!(candidate.panel_y + candidate.panel_h <= 1080);
    }

    /// Fixed Top/Bottom/Left/Right positions name their side and preserve the preview.
    #[test]
    fn a_fixed_position_places_the_panel_on_the_side_it_names() {
        use crate::config::config::InfoPanelMode;
        let base = preview(800, 300, 400, 300);
        for (position, side) in [
            (InfoPanelPosition::Top, InfoPanelSide::Top),
            (InfoPanelPosition::Bottom, InfoPanelSide::Bottom),
            (InfoPanelPosition::Left, InfoPanelSide::Left),
            (InfoPanelPosition::Right, InfoPanelSide::Right),
        ] {
            let context = panel_context(
                position,
                InfoPanelMode::SingleLine,
                InfoPanelMode::OneColumn,
            );
            let candidate = resolve_info_panel(base, screen(), &context);
            assert_eq!(candidate.side, side, "{position:?}");
            assert!(candidate.preserved, "{position:?}");
        }
    }

    fn columns_panel_context(
        position: InfoPanelPosition,
        vertical: InfoPanelMode,
    ) -> HoverInfoPanelContext {
        let items: Vec<String> = (1..=10)
            .map(|index| format!("Fact {index}: {}", "x".repeat(6 + index * 4)))
            .collect();
        let mut context = panel_context(position, InfoPanelMode::SingleLine, vertical);
        context.detail = items.join(" · ");
        context.items = items;
        context
    }

    fn panel_width_at_columns(context: &HoverInfoPanelContext, columns: usize) -> i32 {
        cached_info_panel_layout_for(0, context.dpi, &context.title, &context.items, columns)
            .width
            .max(1)
    }

    /// Fixed vertical side too narrow for configured columns narrows columns until it fits,
    /// leaving the preview at its pointer-placed position.
    #[test]
    fn a_fixed_vertical_panel_narrows_its_columns_to_fit_the_border() {
        for position in [InfoPanelPosition::Right, InfoPanelPosition::Left] {
            let context = columns_panel_context(position, InfoPanelMode::FiveColumns);
            let widths: Vec<i32> = (1..=5)
                .map(|columns| panel_width_at_columns(&context, columns))
                .collect();
            assert!(
                widths[4] > widths[1],
                "five columns ({}) must be wider than two ({})",
                widths[4],
                widths[1]
            );
            let border_space = widths[1];
            let base = match position {
                InfoPanelPosition::Right => preview(1920 - border_space - 500, 300, 500, 400),
                _ => preview(border_space, 300, 500, 400),
            };
            let expected_columns = (1..=5)
                .rev()
                .find(|&columns| widths[columns - 1] <= border_space)
                .unwrap();
            assert!(expected_columns < 5, "the border asks for fewer than five");
            let candidate = resolve_info_panel(base, screen(), &context);
            let expected_side = match position {
                InfoPanelPosition::Right => InfoPanelSide::Right,
                _ => InfoPanelSide::Left,
            };
            assert_eq!(candidate.side, expected_side, "{position:?}");
            assert_eq!(candidate.mode, mode_with_columns(expected_columns));
            assert_eq!(candidate.panel_w, widths[expected_columns - 1]);
            assert!(candidate.preserved, "the preview keeps its place");
            assert_eq!(candidate.layout, base);
            assert_eq!(
                candidate.panel_x,
                match position {
                    InfoPanelPosition::Right => base.pos_x + base.preview_w as i32,
                    _ => base.pos_x - candidate.panel_w,
                }
            );
        }
    }

    /// Even one column can exceed the border: the preview shrinks from its panel-side edge
    /// until the panel fits rather than moving across the pointer.
    #[test]
    fn a_fixed_vertical_panel_shrinks_the_preview_when_one_column_still_does_not_fit() {
        for position in [InfoPanelPosition::Right, InfoPanelPosition::Left] {
            let mut context = panel_context(
                position,
                InfoPanelMode::SingleLine,
                InfoPanelMode::FiveColumns,
            );
            context.items = vec!["Kind: Image".to_string()];
            context.detail = context.items.join(" · ");
            let panel_w = panel_width_at_columns(&context, 1);
            assert!(
                panel_w < 320,
                "the one column panel must leave room to shrink"
            );
            let base = match position {
                InfoPanelPosition::Right => preview(1600, 200, 300, 300),
                _ => preview(20, 200, 300, 300),
            };
            let candidate = resolve_info_panel(base, screen(), &context);
            assert_eq!(candidate.mode, InfoPanelMode::OneColumn, "{position:?}");
            assert!(!candidate.preserved);
            assert_eq!(candidate.panel_w, panel_w);
            assert!(candidate.panel_h <= base.preview_h as i32);
            let expected_w = match position {
                InfoPanelPosition::Right => 1920 - panel_w - base.pos_x,
                _ => base.pos_x + base.preview_w as i32 - panel_w,
            };
            assert_eq!(candidate.layout.preview_w as i32, expected_w);
            assert!(candidate.layout.preview_w < base.preview_w);
            assert!(candidate.layout.preview_h < base.preview_h);
            match position {
                InfoPanelPosition::Right => {
                    assert_eq!(candidate.layout.pos_x, base.pos_x);
                    assert_eq!(
                        candidate.panel_x,
                        candidate.layout.pos_x + candidate.layout.preview_w as i32
                    );
                }
                _ => {
                    assert_eq!(
                        candidate.layout.pos_x + candidate.layout.preview_w as i32,
                        base.pos_x + base.preview_w as i32
                    );
                    assert_eq!(
                        candidate.panel_x + candidate.panel_w,
                        candidate.layout.pos_x
                    );
                }
            }
            match position {
                InfoPanelPosition::Right => assert_eq!(candidate.panel_x + candidate.panel_w, 1920),
                _ => assert_eq!(candidate.panel_x, 0),
            }
        }
    }

    /// Single-line vertical panel has no columns to narrow; a too-narrow border shrinks the
    /// preview directly.
    #[test]
    fn a_fixed_single_line_vertical_panel_shrinks_the_preview_to_fit_the_border() {
        let mut context = panel_context(
            InfoPanelPosition::Right,
            InfoPanelMode::SingleLine,
            InfoPanelMode::SingleLine,
        );
        context.items = vec!["Kind: Image".to_string()];
        context.detail = context.items.join(" · ");
        let single_w =
            cached_single_line_width(&context.title, &context.detail, context.dpi).clamp(1, 1920);
        let base = preview(1600, 200, 300, 300);
        let candidate = resolve_info_panel(base, screen(), &context);
        assert_eq!(candidate.mode, InfoPanelMode::SingleLine);
        assert_eq!(candidate.panel_w, single_w);
        assert!(!candidate.preserved);
        assert!(candidate.layout.preview_w < base.preview_w);
        assert_eq!(candidate.layout.pos_x, base.pos_x);
        assert!(candidate.panel_x + candidate.panel_w <= 1920);
    }

    /// Regression: a preview planned right of the cursor at the right border (or mirror at
    /// left) must not be pushed over the cursor by panel reservation (would dismiss/re-show
    /// forever).
    #[test]
    fn a_fixed_vertical_panel_never_pushes_the_preview_over_the_cursor() {
        use crate::config::config::PreviewScale;
        let bounds = screen();
        let gap = logical_px(96, POINTER_STANDOFF_PIXELS);
        let cases = [
            (
                InfoPanelPosition::Right,
                InfoPanelMode::FiveColumns,
                700,
                500,
            ),
            (
                InfoPanelPosition::Left,
                InfoPanelMode::FiveColumns,
                700,
                500,
            ),
            (
                InfoPanelPosition::Right,
                InfoPanelMode::SingleLine,
                700,
                500,
            ),
            (InfoPanelPosition::Left, InfoPanelMode::SingleLine, 100, 500),
        ];
        for (position, vertical, cursor_x, cursor_y) in cases {
            let placement = HoverPlacement {
                orig_dims: (600, 400),
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: PreviewScale::FitToScreen,
                at_the_pointer_corner: false,
            };
            let base = compute_mouse_layout(cursor_x, cursor_y, placement, bounds, 96)
                .expect("a base layout");
            let context = panel_context(position, InfoPanelMode::SingleLine, vertical);
            let layout = apply_info_panel_layout(base, bounds, Some(&context));
            let (left, top) = (layout.pos_x, layout.pos_y);
            let (right, bottom) = (
                layout.pos_x + layout.preview_w as i32,
                layout.pos_y + layout.preview_h as i32,
            );
            let clear = left >= cursor_x + gap
                || right <= cursor_x - gap
                || top >= cursor_y + gap
                || bottom <= cursor_y - gap;
            assert!(
                clear,
                "{position:?}/{vertical:?}: preview ({left},{top},{right},{bottom}) covers cursor ({cursor_x},{cursor_y})"
            );
        }
    }

    /// Preview filling the display: the panel strip is reserved and the preview scales into
    /// what remains instead of overlapping the panel.
    #[test]
    fn a_preview_filling_the_display_gives_room_to_the_panel_rather_than_overlapping_it() {
        use crate::config::config::InfoPanelMode;
        let base = preview(0, 0, 1920, 1080);
        let context = panel_context(
            InfoPanelPosition::Right,
            InfoPanelMode::SingleLine,
            InfoPanelMode::OneColumn,
        );
        let candidate = resolve_info_panel(base, screen(), &context);
        assert_eq!(candidate.side, InfoPanelSide::Right);
        assert!(!candidate.preserved);
        assert!(candidate.layout.preview_w < 1920);
        assert!(candidate.layout.preview_h <= 1080);
        assert_eq!(
            candidate.panel_x,
            candidate.layout.pos_x + candidate.layout.preview_w as i32
        );
        assert!(candidate.panel_x + candidate.panel_w <= 1920);
        assert!(candidate.panel_y + candidate.panel_h <= 1080);
    }

    /// No info panel context: `apply_info_panel_layout` returns the layout unchanged.
    #[test]
    fn apply_info_panel_layout_leaves_layouts_without_a_panel_alone() {
        let base = preview(800, 0, 300, 1080);
        assert_eq!(apply_info_panel_layout(base, screen(), None), base);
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
        assert_eq!(
            apply_bar_layout(planned(), HoverChromeBar::InfoPanel, 96),
            planned()
        );
        assert!(!is_opaque_bar(HoverChromeBar::InfoPanel));
    }

    /// Serialises handover tests: they mutate process-global `HOVER_CHROME_STATE` and
    /// `INFO_PANEL_HANDOVER`.
    static HANDOVER_TEST_LOCK: Mutex<()> = Mutex::new(());

    /// Stand a hover `Info Panel` chrome state for a handover test, with no strip window on
    /// screen (the state machine decides whether it would be hidden).
    fn stand_info_panel_chrome() {
        if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
            *held = Some(HoverChromeState {
                title: "sample.png".to_string(),
                detail: "Kind: Image".to_string(),
                items: vec!["Kind: Image".to_string()],
                style: HoverChromeBar::InfoPanel,
                info_panel: InfoPanelStyle::default(),
                panel_side: None,
                panel_mode: None,
                transparency: 25,
                dpi: 96,
            });
        }
        INFO_PANEL_HANDOVER.store(false, Ordering::SeqCst);
    }

    #[test]
    fn a_hover_dismissal_keeps_the_info_panel_while_the_pin_handover_is_pending() {
        let _serial = HANDOVER_TEST_LOCK
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        stand_info_panel_chrome();
        INFO_PANEL_HANDOVER.store(true, Ordering::SeqCst);

        dismiss_hover();
        assert!(
            INFO_PANEL_HANDOVER.load(Ordering::SeqCst),
            "a late hide of the hover does not take the stand-in panel down"
        );
        assert!(
            HOVER_CHROME_STATE
                .lock()
                .ok()
                .is_some_and(|held| held.is_some()),
            "the strip's state is still there to hand over"
        );

        finish_handover();
        assert!(!INFO_PANEL_HANDOVER.load(Ordering::SeqCst));
        assert!(
            HOVER_CHROME_STATE
                .lock()
                .ok()
                .is_some_and(|held| held.is_none()),
            "once the pin's own panel is shown the stand-in is cleared"
        );
    }

    #[test]
    fn a_hover_dismissal_clears_the_strip_when_no_handover_is_pending() {
        let _serial = HANDOVER_TEST_LOCK
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        stand_info_panel_chrome();

        dismiss_hover();
        assert!(!INFO_PANEL_HANDOVER.load(Ordering::SeqCst));
        assert!(
            HOVER_CHROME_STATE
                .lock()
                .ok()
                .is_some_and(|held| held.is_none()),
            "without a handover the hover's chrome goes as it always did"
        );
    }

    #[test]
    fn a_hand_over_without_a_strip_on_screen_takes_the_chrome_down_as_usual() {
        let _serial = HANDOVER_TEST_LOCK
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        stand_info_panel_chrome();

        hand_over_to_pin();
        assert!(!INFO_PANEL_HANDOVER.load(Ordering::SeqCst));
        assert!(
            HOVER_CHROME_STATE
                .lock()
                .ok()
                .is_some_and(|held| held.is_none()),
            "there is no strip on screen to stand in"
        );
    }

    #[test]
    fn only_a_persisted_info_panel_is_kept_for_the_pin() {
        use crate::config::config::HoverChromeBar;
        assert!(is_persisted_info_panel(
            HoverChromeBar::InfoPanel,
            true,
            HoverChromeBar::InfoPanel
        ));
        assert!(!is_persisted_info_panel(
            HoverChromeBar::InfoPanel,
            false,
            HoverChromeBar::InfoPanel
        ));
        assert!(!is_persisted_info_panel(
            HoverChromeBar::InfoPanel,
            true,
            HoverChromeBar::ChromeBar
        ));
        assert!(!is_persisted_info_panel(
            HoverChromeBar::ChromeBar,
            true,
            HoverChromeBar::InfoPanel
        ));
    }

    #[test]
    fn a_handover_keeps_the_hover_strip_only_until_the_pin_panel_can_take_over() {
        assert!(handover_waits_for_the_pin_panel(true, true, true));
        assert!(
            !handover_waits_for_the_pin_panel(false, true, true),
            "no handover leaves the strip to its usual hide"
        );
        assert!(
            !handover_waits_for_the_pin_panel(true, false, true),
            "a panel the pin no longer keeps has no stand-in"
        );
        assert!(
            !handover_waits_for_the_pin_panel(true, true, false),
            "a pin that has ended leaves no panel to hand over to"
        );
    }
}
