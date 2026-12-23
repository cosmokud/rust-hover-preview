//! The chrome a hovered preview wears (see `Information -> Chrome Bar` and `Info Panel`).
//!
//! It is a small layered window of its own, carried above the hover's picture the way a pin's
//! caption is carried above its band (see `pin_chrome_strips`): the hover's media may be the
//! layered preview window, a top-level host carrying a player's picture, or the browser window a
//! page is drawn in, and one strip above all three keeps the chrome in one place whichever kind
//! the hover turned out to be. Its pixels are painted by `pin_chrome::paint_hover_chrome` from the
//! same palette and title layout as a pin's caption, with no command buttons — a hover is not a
//! window the user is working in.
//!
//! There are three kinds of chrome. `ChromeBar` is the opaque title bar that takes its own rows
//! above the preview: `apply_bar_layout` shrinks the media into the box left below it, so the
//! strip never overlaps a pixel of the file. `ChromeBarTransparent` draws the same bar
//! translucent over the top of the preview without changing the layout, its transparency read
//! from `hover_chrome_transparency`. `InfoPanel` draws a themed panel beside or around the
//! preview carrying the file's name and captioned facts: its `Position` names the side (or
//! `Best` lets the layout pick the side that leaves the preview the most room), its `Columns`
//! setting chooses the layout for the horizontal (top/bottom) and vertical (left/right) sides,
//! and `apply_info_panel_layout` reserves the panel's room in the preview's box so the preview
//! is scaled into what is left rather than covered. `None` draws no chrome at all, which is the
//! default.
//!
//! The strip follows the window the hover is actually showing: `sync` asks which of the preview
//! window, the hover film host or the browser is visible and places the strip against that
//! window's client box. Pinning takes the hover's chrome down, and the strip is hidden whenever
//! no hover is on screen.

use super::*;
use crate::config::config::{HoverChromeBar, InfoPanelMode, InfoPanelPosition, InfoPanelStyle};
use crate::text::pin_chrome::{self, ChromePalette};
use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
use std::sync::Mutex;
use windows::core::w;
use windows::Win32::UI::WindowsAndMessaging::GetClientRect;

/// Which side of the preview an info panel was placed on. The horizontal sides use the
/// `Info Panel -> Columns -> Horizontal` setting, the vertical sides the `Vertical` one.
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

    /// The side's place in the layout's preference order: the outer side first on each axis, so
    /// a panel with room to the right of the preview goes right and one with room below goes
    /// below.
    pub(super) fn rank(self) -> u8 {
        match self {
            Self::Right => 4,
            Self::Left => 3,
            Self::Bottom => 2,
            Self::Top => 1,
        }
    }
}

/// What the info panel needs to lay itself out: captured with the hover alongside the chrome
/// state so a pending load following the pointer can place the panel again without reading the
/// file or the configuration.
#[derive(Clone)]
pub(super) struct HoverInfoPanelContext {
    pub(super) title: String,
    pub(super) detail: String,
    pub(super) items: Vec<String>,
    pub(super) style: InfoPanelStyle,
    pub(super) dpi: u32,
}

/// The bits of one hover's chrome that are captured when the hover begins: the file's name, the
/// facts its verbosity asks for, and how the chrome is drawn.
#[derive(Clone)]
struct HoverChromeState {
    title: String,
    detail: String,
    /// The facts one by one, which is what the columns panel flows into its columns; `detail`
    /// is the same facts joined with ` · ` for the bar and the single-line panel.
    items: Vec<String>,
    style: HoverChromeBar,
    info_panel: InfoPanelStyle,
    /// The side `apply_info_panel_layout` resolved for this hover, which `sync` paints the panel
    /// against.
    panel_side: Option<InfoPanelSide>,
    /// The panel arrangement `apply_info_panel_layout` settled on for that side: the configured
    /// mode when it fits, or fewer columns or the single line when the border left no room for
    /// the configured one. `sync` paints what the layout reserved room for.
    panel_mode: Option<InfoPanelMode>,
    transparency: u32,
    dpi: u32,
}

static HOVER_CHROME_STATE: Mutex<Option<HoverChromeState>> = Mutex::new(None);
static HOVER_CHROME_HWND: AtomicIsize = AtomicIsize::new(0);
/// Whether the strip on screen is a hover `Info Panel` kept as a stand-in while a pin being
/// taken up gets its own persistent panel on screen (see `hand_over_to_pin`).
static INFO_PANEL_HANDOVER: AtomicBool = AtomicBool::new(false);

thread_local! {
    /// The GDI surface the bar's name and facts are painted into, kept between hovers.
    static HOVER_CHROME_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };
    /// What the strip's layered surface was last painted from, so an animated hover's frame
    /// cadence does not re-measure and re-draw the title sixty times a second.
    static HOVER_CHROME_PAINTED: RefCell<Option<HoverChromePainted>> = const { RefCell::new(None) };
    /// The info panel's columns layout and what it was measured from, so an animated hover does
    /// not re-measure every line of its panel on every frame cadence.
    static INFO_PANEL_LAYOUT: RefCell<Option<(InfoPanelLayoutKey, pin_chrome::InfoPanelLayout)>> =
        const { RefCell::new(None) };
    /// The natural width of a single-line info panel and what it was measured from.
    static INFO_PANEL_SINGLE_LINE: RefCell<Option<(SingleLineWidthKey, i32)>> =
        const { RefCell::new(None) };
}

#[derive(PartialEq, Eq)]
struct SingleLineWidthKey {
    title: String,
    detail: String,
    dpi: u32,
}

/// The natural width of a single-line info panel, measured once per title/facts/dpi so an
/// animated hover does not ask GDI for it on every frame cadence.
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

/// The columns panel layout for these inputs, measured the first time and kept while every
/// input it was measured from stands: a film plays at the frame cadence and its panel has no
/// business asking GDI for every line's width sixty times a second. The layout planner asks
/// this for each candidate side as well, so one hover measures a side's panel once.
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

/// The columns panel layout for this hover at this width.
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

/// The height a hover preview's chrome bar occupies at a display's scale: the same strip height
/// a pinned window's caption takes (see `pinned_caption_height`).
pub(super) fn bar_height(dpi: u32) -> i32 {
    pinned_caption_height(dpi, None).max(1)
}

/// Take the hover's chrome down and forget the file it said, called when a hover is going away
/// or a pin takes the screen.
pub(super) fn clear() {
    INFO_PANEL_HANDOVER.store(false, Ordering::SeqCst);
    if let Ok(mut held) = HOVER_CHROME_STATE.lock() {
        *held = None;
    }
    unsafe { hide_strip() };
}

/// Whether a hover chrome style is an `Info Panel` the pin keeps in Pin Mode (`persist` is
/// `Information -> Info Panel -> Persist in Pin Mode` and `bar` the configured chrome bar).
fn is_persisted_info_panel(style: HoverChromeBar, persist: bool, bar: HoverChromeBar) -> bool {
    style == HoverChromeBar::InfoPanel && persist && bar == HoverChromeBar::InfoPanel
}

/// Whether a hover `Info Panel` is the panel the pin keeps in Pin Mode, so the strip on screen is
/// the same panel the pin's own persistent popup is about to show in its place.
fn pin_keeps_this_info_panel(state: &HoverChromeState) -> bool {
    CONFIG.lock().ok().is_some_and(|config| {
        is_persisted_info_panel(
            state.style,
            config.hover_info_panel_persist_in_pin_mode,
            config.hover_chrome_bar,
        )
    })
}

/// Whether the strip window is on screen right now.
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

/// Hand the hover's `Info Panel` over to the pin being taken up: keep the strip on screen as the
/// stand-in for the pin's own persistent panel rather than taking it down before that panel is
/// painted, and take it down as usual when the hover has no panel the pin keeps.
///
/// **A strip hidden before the pin's panel is up is the desktop showing through the panel's
/// place for as long as the take-up and the pin's first paint take.** The pin's own panel is
/// shown in the same turn (see `pin_info_panel::sync` and `finish_handover`), so the strip can
/// stand in until then without either panel leaving a hole.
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

/// Whether a pending handover keeps the hover's strip on screen: the hover panel is still the one
/// the pin keeps, and a pin is up or being taken up for its own panel to arrive beside.
fn handover_waits_for_the_pin_panel(
    pending: bool,
    still_wanted: bool,
    pin_up_or_taking_up: bool,
) -> bool {
    pending && still_wanted && pin_up_or_taking_up
}

/// The pin's own persistent `Info Panel` is on screen: let the hover's stand-in go.
pub(super) fn finish_handover() {
    if INFO_PANEL_HANDOVER.swap(false, Ordering::SeqCst) {
        clear();
    }
}

/// Take the hover's chrome down with the hover, except while the strip is standing in for a pin's
/// own panel that is still on its way (see `hand_over_to_pin`).
pub(super) fn dismiss_hover() {
    if INFO_PANEL_HANDOVER.load(Ordering::SeqCst) {
        return;
    }
    clear();
}

/// Hide the strip from a thread that does not own it — the Explorer hook's `hide_preview` runs
/// on its own thread and posts the preview window's hide; the strip's hide is posted the same
/// way so it never blocks that thread.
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

/// Capture what this hover's chrome says before the load begins. Called on the preview loop
/// where the hover's `HoverFacts` are in hand, so the strip never opens a file on the paint path.
/// Answers the info panel's own context when the hover wears one, which the layout reserves room
/// for and a pending load keeps to place the panel again as the pointer moves.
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

/// A candidate placement of the info panel: the preview box it leaves and the panel's own box.
#[derive(Clone, Copy)]
#[cfg_attr(not(test), allow(dead_code))]
struct InfoPanelCandidate {
    side: InfoPanelSide,
    /// The arrangement the panel was laid out in for this side, which can be fewer columns than
    /// configured when the side border had no room for them.
    mode: InfoPanelMode,
    layout: PreviewLayout,
    panel_x: i32,
    panel_y: i32,
    panel_w: i32,
    panel_h: i32,
    /// Whether the preview kept the exact size and place it had before the panel was reserved.
    preserved: bool,
}

impl InfoPanelCandidate {
    fn area(&self) -> i64 {
        self.layout.preview_w as i64 * self.layout.preview_h as i64
    }

    /// Whether this side's panel orientation matches the preview's own shape: a portrait
    /// preview leaves its room to the sides, a landscape one above and below.
    fn matches_aspect(&self, base: PreviewLayout) -> bool {
        let portrait = base.preview_h >= base.preview_w;
        if portrait {
            !self.side.horizontal()
        } else {
            self.side.horizontal()
        }
    }

    /// A candidate is better when it leaves the preview where it was; then when it leaves it
    /// more pixels; ties go to the orientation that suits the preview's shape, then to the outer
    /// side (`Right` over `Left`, `Bottom` over `Top`) so a preview with room on both sides keeps
    /// the panel on the right/bottom.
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

pub(super) fn clamp_axis(value: i32, low: i32, high: i32) -> i32 {
    if high < low {
        low
    } else {
        value.clamp(low, high)
    }
}

/// The box left for the preview once the panel's strip is taken off `side` of the display.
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

/// The arrangement `side` uses from the configuration: the horizontal (top/bottom) side reads
/// the horizontal setting and the vertical (left/right) side the vertical one.
pub(super) fn side_mode(side: InfoPanelSide, context: &HoverInfoPanelContext) -> InfoPanelMode {
    if side.horizontal() {
        context.style.horizontal
    } else {
        context.style.vertical
    }
}

/// The mode with `columns` columns, for a panel narrowed from its configured column count.
pub(super) fn mode_with_columns(columns: usize) -> InfoPanelMode {
    match columns.clamp(1, 5) {
        1 => InfoPanelMode::OneColumn,
        2 => InfoPanelMode::TwoColumns,
        3 => InfoPanelMode::ThreeColumns,
        4 => InfoPanelMode::FourColumns,
        _ => InfoPanelMode::FiveColumns,
    }
}

/// The panel's size on `side` for a preview `preview_w` wide: the horizontal (top/bottom) panel
/// spans the preview's width, the vertical (left/right) one takes its natural width.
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

/// The panel's size on `side` for a preview `preview_w` wide at an explicit `mode`, which the
/// fixed vertical sides narrow from the configured column count to fit beside the preview.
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

/// Plan one side: fit the preview into the room left beside the panel's strip (never enlarging
/// it, keeping its aspect and as much of its place on the display as fits), and set the panel
/// against the preview's edge on that side.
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
    // A horizontal panel spans the preview's width, so shrinking the preview can re-wrap the
    // panel and change its height. Three passes settle that; the final pass below measures the
    // panel at the settled width.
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

/// Plan a fixed vertical side (`Left` or `Right`). The border on that side may not leave room
/// for the configured panel beside the preview: when it does not, the configured column mode is
/// narrowed one column at a time (down to a single column) until the panel fits beside the
/// preview without the preview having to give up its place — a preview pushed off its own place
/// there can land over the pointer and make a hover blink between shown and hidden. If even a
/// single column (or the single line, which has no columns to narrow) does not fit, the preview
/// is made smaller while keeping the edge away from the panel where it was, so the panel fits on
/// the border and the preview stays a subset of the box it was planned in.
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
            // The preview starts so close to the border that not even a sliver fits beside it
            // where it stood: shrink it to a single pixel and set it hard against the panel, so
            // the panel still lands inside the display and beside the preview rather than over
            // it.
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

/// The side the info panel takes for this preview box: the configured one, or for `Best` the
/// candidate leaving the preview the most pixels (ties to the orientation that suits the
/// preview's shape, then to the outer side).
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

/// Reserve the info panel's room in a hover's planned layout: the preview is fitted into the
/// room left beside the panel's strip, so the panel never covers the file's pixels and the
/// preview keeps as much of the display as the chosen side leaves it. A hover that wears no
/// panel is left as it was. The resolved side is remembered for `sync`, which paints the panel
/// against the preview that actually landed.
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

/// Whether a preview layout was adjusted for the opaque bar, which is what makes the loader
/// target the adjusted media box directly rather than re-applying its scale share to the room.
pub(super) fn is_opaque_bar(style: HoverChromeBar) -> bool {
    style == HoverChromeBar::ChromeBar
}

/// Paint and place the hover's chrome over whatever window the hover is showing in. Called
/// once per preview loop tick after the windows have been placed; a hidden or pinned preview
/// leaves nothing of the strip on screen.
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
                // The hover's panel stands in until the pin's own panel is painted and shown;
                // hiding it now is the desktop showing through the panel's place.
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

    /// A portrait preview that already fills the display's height leaves its room to the sides,
    /// and with room on both sides the panel takes the right one.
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

    /// When the preview already stands on the right with no room past it, the panel takes the
    /// left side rather than pushing the preview off the place its position algorithm gave it.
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

    /// A landscape preview spanning the display's width leaves its room above and below, and
    /// the panel takes the bottom one.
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

    /// The four fixed positions name their side outright.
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

    /// A fixed side with no room beside the preview for its configured columns narrows the
    /// columns until the panel fits, leaving the preview where the pointer placement put it
    /// rather than pushing it onto the pointer.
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

    /// Even one column can be wider than the border beside a preview, so the preview itself is
    /// made smaller — keeping the edge away from the panel where it stood — until the panel
    /// fits, rather than moving the preview across the pointer.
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

    /// The single line has no columns to narrow, so a border too narrow for it takes the same
    /// preview shrink directly.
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

    /// The bug these narrowings fix: a preview planned to the right of the cursor on the right
    /// border, or the left border's mirror, must not be pushed across the cursor by the panel's
    /// reservation — that preview is dismissed on touch and re-shown forever.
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

    /// A preview filling the display has no room beside the panel without giving some up, so
    /// the panel's strip is reserved and the preview is scaled into what is left.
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

    /// A hover wearing no info panel is left alone by the layout step.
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

    static HANDOVER_TEST_LOCK: Mutex<()> = Mutex::new(());

    /// Stand a hover `Info Panel`'s chrome state where a handover test can take it away, with no
    /// strip window on screen (the state machine decides whether it would be hidden).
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
