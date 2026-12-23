//! The hover `Info Panel` that persists in Pin Mode (`Information -> Info Panel -> Persist in
//! Pin Mode`).
//!
//! The panel is the same panel a hover preview wears: the file's name and the captioned facts
//! `Information -> Verbosity -> Hover Preview` asks for, arranged in `Position`'s side and
//! `Columns`'s arrangement, painted in the chrome theme's palette. It is carried in a top-level
//! layered popup of its own, owned by the pin's window, placed beside the pin's window on the side
//! the settings name so it never covers the pin's media. It follows the pin's moves and resizes,
//! hides with a collapsed or hidden pin, and reads the pin's own path and captured facts on every
//! sync, so an update the pin takes on (a `Pin Mode -> Update Preview` pick, `Follow Selection` or
//! a walk) repaints the panel with the new file's name and facts and lays it out again with the
//! current tray `Position` and `Columns` settings.
//!
//! The text in the panel is selectable: a press on a line starts a selection drag that the panel
//! itself captures, so the pointer can leave the text (or the panel) and the selection still walks
//! the text rather than starting a window move; `Ctrl`+`C` copies what is selected. A press on
//! the panel that is not on text is a press on the pin's background: it clears the selection and
//! begins the same move drag a press on the pin's media begins, so the preview and the panel travel
//! together. A right-click opens the pin's own themed menu on its `Info Panel` page: a
//! `Copy Details` row above the pin's rows, which puts every fact the panel says about the file
//! on the clipboard, whether or not any of it is selected.

use super::*;
use crate::config::config::{
    HoverChromeBar, HoverInfoMode, InfoPanelMode, InfoPanelPosition, InfoPanelStyle,
};
use crate::text::pin_chrome::{self, ChromePalette, InfoPanelTextLine};
use std::cell::Cell;
use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Input::KeyboardAndMouse::{GetCapture, ReleaseCapture, SetCapture};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetWindowLongPtrW, GetWindowRect,
    GetWindowThreadProcessId, IsIconic, IsWindow, IsWindowVisible, LoadCursorW, RegisterClassExW,
    SetCursor, SetWindowLongPtrW, SetWindowPos, ShowWindow, ShowWindowAsync, GWLP_HWNDPARENT,
    GWL_STYLE, HWND_NOTOPMOST, HWND_TOPMOST, IDC_ARROW, IDC_IBEAM, SWP_NOACTIVATE, SWP_SHOWWINDOW,
    SW_HIDE, ULW_ALPHA, WM_CAPTURECHANGED, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MOUSEMOVE,
    WM_RBUTTONDOWN, WM_SETCURSOR, WNDCLASSEXW, WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW,
    WS_POPUP, WS_VISIBLE,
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
    /// The text lines the panel is showing, with their character columns, for hit-testing and a
    /// selection; built from the same layout the surface was painted from.
    static INFO_PANEL_TEXT: RefCell<Option<Vec<InfoPanelTextLine>>> = const { RefCell::new(None) };
    /// The selection the reader made in the panel's text, if any.
    static INFO_PANEL_SELECTION: RefCell<Option<PanelTextSelection>> = const { RefCell::new(None) };
    /// Whether the panel itself holds the pointer for a selection drag.
    static INFO_PANEL_SELECTING: Cell<bool> = const { Cell::new(false) };
    /// Where the panel window was last placed and which band it was put in, so an unchanged panel
    /// is not repositioned or re-shown on every sync a pin paint or move asks for.
    static INFO_PANEL_SHOWN_AT: Cell<Option<PanelPlacement>> = const { Cell::new(None) };
}

/// Where the panel window was last put and whether it was put in the topmost band.
#[derive(Clone, Copy, PartialEq, Eq)]
struct PanelPlacement {
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    topmost: bool,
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

/// A place in the panel's text: a line in the order the panel placed them and a character
/// boundary within it, from 0 to the number of characters in the line.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
struct PanelTextPos {
    line: usize,
    character: usize,
}

/// One end of a text selection in the panel, kept as anchor and moving caret so a drag that runs
/// backwards selects the same text as one that runs forwards.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct PanelTextSelection {
    anchor: PanelTextPos,
    caret: PanelTextPos,
}

impl PanelTextSelection {
    fn ordered(self) -> (PanelTextPos, PanelTextPos) {
        if self.anchor <= self.caret {
            (self.anchor, self.caret)
        } else {
            (self.caret, self.anchor)
        }
    }

    fn is_empty(self) -> bool {
        self.anchor == self.caret
    }
}

fn line_character_count(line: &InfoPanelTextLine) -> usize {
    line.text.chars().count()
}

/// Whether a point in the panel's own coordinates is on the glyphs of this line. The one-pixel
/// room the painter leaves before the run's origin belongs to the run, so the first pixel of a line
/// is still a press on its text rather than the panel's background.
fn line_contains_point(line: &InfoPanelTextLine, x: i32, y: i32) -> bool {
    let left = line.x - 1;
    let right = line.x + line.width.max(1);
    let top = line.y;
    let bottom = line.y + line.height.max(1);
    x >= left && x < right && y >= top && y < bottom
}

/// The character boundary nearest `x` in this line, clamped to the line's ends so a pointer that
/// has left the text keeps selecting the first or last character rather than stopping.
fn character_near(line: &InfoPanelTextLine, x: i32) -> usize {
    if line.offsets.is_empty() {
        return 0;
    }
    let count = line_character_count(line);
    let relative = x - line.x;
    let mut best = 0usize;
    let mut best_distance = i32::MAX;
    for (index, offset) in line.offsets.iter().enumerate().take(count + 1) {
        let distance = (relative - *offset).abs();
        if distance < best_distance {
            best_distance = distance;
            best = index;
        }
    }
    best
}

/// The text position under a point of the panel, or nothing where the point is on the panel's
/// background (its padding, the gaps between lines or between columns).
fn text_hit(lines: &[InfoPanelTextLine], x: i32, y: i32) -> Option<PanelTextPos> {
    lines.iter().enumerate().find_map(|(line, text)| {
        line_contains_point(text, x, y).then(|| PanelTextPos {
            line,
            character: character_near(text, x),
        })
    })
}

/// The text position nearest any point, even one well away from the text: the vertical distance
/// to a line's cell picks the row (so a pointer level with a line reads that line rather than a
/// wider one elsewhere), the horizontal distance to its glyphs picks the column, and the line's
/// nearest character boundary picks the character. This is what keeps a selection drag begun on
/// text a selection drag wherever the pointer goes.
fn nearest_text_position(lines: &[InfoPanelTextLine], x: i32, y: i32) -> Option<PanelTextPos> {
    let mut best: Option<((i64, i64), usize)> = None;
    for (index, line) in lines.iter().enumerate() {
        let left = line.x - 1;
        let right = line.x + line.width.max(1);
        let top = line.y;
        let bottom = line.y + line.height.max(1);
        let dx = if x < left {
            left - x
        } else if x > right {
            x - right
        } else {
            0
        };
        let dy = if y < top {
            top - y
        } else if y > bottom {
            y - bottom
        } else {
            0
        };
        let distance = ((dy as i64) * (dy as i64), (dx as i64) * (dx as i64));
        if best.is_none_or(|(nearest, _)| distance < nearest) {
            best = Some((distance, index));
        }
    }
    let (_, index) = best?;
    let line = &lines[index];
    Some(PanelTextPos {
        line: index,
        character: character_near(line, x),
    })
}

/// What a selection takes out of the panel's text: the covered characters of each line, the two
/// ends cut to the characters the selection names, joined the way Windows joins lines. Nothing is
/// taken for an empty selection or one with no text under it.
fn selection_text(lines: &[InfoPanelTextLine], selection: PanelTextSelection) -> Option<String> {
    if selection.is_empty() || lines.is_empty() {
        return None;
    }
    let (start, end) = selection.ordered();
    let mut parts = Vec::new();
    for line_index in start.line..=end.line {
        let Some(line) = lines.get(line_index) else {
            break;
        };
        let count = line_character_count(line);
        let from = if line_index == start.line {
            start.character.min(count)
        } else {
            0
        };
        let to = if line_index == end.line {
            end.character.min(count)
        } else {
            count
        };
        let part: String = line
            .text
            .chars()
            .skip(from)
            .take(to.saturating_sub(from))
            .collect();
        parts.push(part);
    }
    let text = parts.join("\r\n");
    (!text.is_empty()).then_some(text)
}

/// The rectangles the selection's wash covers, one per line range: the pixels from the first
/// selected character's boundary to the last's, over that line's cell.
fn selection_rects(
    lines: &[InfoPanelTextLine],
    selection: Option<PanelTextSelection>,
) -> Vec<RECT> {
    let Some(selection) = selection.filter(|selection| !selection.is_empty()) else {
        return Vec::new();
    };
    let (start, end) = selection.ordered();
    let mut rects = Vec::new();
    for line_index in start.line..=end.line {
        let Some(line) = lines.get(line_index) else {
            continue;
        };
        let count = line_character_count(line);
        let from = if line_index == start.line {
            start.character.min(count)
        } else {
            0
        };
        let to = if line_index == end.line {
            end.character.min(count)
        } else {
            count
        };
        if to <= from || line.offsets.is_empty() {
            continue;
        }
        let last_offset = line.offsets.len() - 1;
        let x0 = line.x + line.offsets[from.min(last_offset)];
        let x1 = line.x + line.offsets[to.min(last_offset)];
        if x1 > x0 {
            rects.push(RECT {
                left: x0,
                top: line.y,
                right: x1,
                bottom: line.y + line.height.max(1),
            });
        }
    }
    rects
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
    selection: Option<PanelTextSelection>,
}

impl PinInfoPanelPainted {
    fn of(
        plan: &PinInfoPanelBox,
        context: &hover_chrome::HoverInfoPanelContext,
        palette: &ChromePalette,
        selection: Option<PanelTextSelection>,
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
            selection,
        }
    }

    /// Whether the panel's content and colours are what was last painted, without asking about
    /// the selection laid over them: the text geometry and the view can be kept across a drag
    /// that only moves the selection.
    fn matches_content(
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

    fn matches(
        &self,
        plan: &PinInfoPanelBox,
        context: &hover_chrome::HoverInfoPanelContext,
        palette: &ChromePalette,
        selection: Option<PanelTextSelection>,
    ) -> bool {
        self.matches_content(plan, context, palette) && self.selection == selection
    }
}

/// Forget the selection and any selection capture the panel holds. Used when the panel hides, is
/// made again, or its text changes so the places the selection named are gone.
fn forget_selection() {
    INFO_PANEL_SELECTION.with(|cell| {
        *cell.borrow_mut() = None;
    });
    let was_selecting = INFO_PANEL_SELECTING.with(|cell| cell.replace(false));
    if was_selecting {
        let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
        if raw != 0 {
            let hwnd = HWND(raw as *mut _);
            if unsafe { GetCapture() } == hwnd {
                let _ = unsafe { ReleaseCapture() };
            }
        }
    }
}

fn panel_owner() -> Option<HWND> {
    let raw = INFO_PANEL_OWNER.load(Ordering::SeqCst);
    (raw != 0).then_some(HWND(raw as *mut _))
}

fn panel_text_hit(x: i32, y: i32) -> Option<PanelTextPos> {
    INFO_PANEL_TEXT.with(|cell| {
        cell.borrow()
            .as_ref()
            .and_then(|lines| text_hit(lines, x, y))
    })
}

fn panel_cursor_over_text(hwnd: HWND) -> bool {
    let Some((screen_x, screen_y)) = cursor_screen_point() else {
        return false;
    };
    let mut point = POINT {
        x: screen_x,
        y: screen_y,
    };
    if !unsafe { ScreenToClient(hwnd, &mut point) }.as_bool() {
        return false;
    }
    panel_text_hit(point.x, point.y).is_some()
}

/// A press on the panel: on text it starts a selection the panel captures, off text it clears the
/// selection and begins the pin's own move drag so the preview and the panel travel together.
unsafe fn panel_left_press(hwnd: HWND, x: i32, y: i32) {
    let owner = panel_owner()
        .filter(|owner| unsafe { IsWindow(*owner) }.as_bool())
        .unwrap_or_else(pinned_window);

    if let Some(at) = panel_text_hit(x, y) {
        INFO_PANEL_SELECTION.with(|cell| {
            *cell.borrow_mut() = Some(PanelTextSelection {
                anchor: at,
                caret: at,
            });
        });
        INFO_PANEL_SELECTING.with(|cell| cell.set(true));
        let _ = unsafe { SetCapture(hwnd) };
        if !pin_is_focused() {
            unsafe { pin_take_focus(owner, &Win32PinWindow) };
        }
        sync();
        return;
    }

    let had_selection = INFO_PANEL_SELECTION.with(|cell| cell.borrow_mut().take().is_some());
    INFO_PANEL_SELECTING.with(|cell| cell.set(false));
    begin_pin_drag(owner, &Win32PinWindow, PinDragAction::Move, true);
    if !pin_is_focused() {
        unsafe { pin_take_focus(owner, &Win32PinWindow) };
    }
    if had_selection {
        sync();
    }
}

/// What the panel's `Copy Details` row puts on the clipboard for `pin`: every captioned fact the
/// panel says about the file it stands beside, at the hover verbosity the panel is in, or empty
/// when the persistent panel is not asked for. It is read off the pin rather than the painted
/// lines so a single-line panel clipped by its width still copies every fact whole, and the pin
/// is handed in so the menu's paint can ask without taking the pin's lock again.
pub(super) fn details_for(pin: &PinnedPreview) -> String {
    current_pin_info_panel_mode()
        .map(|mode| pin.info.info_panel_facts_in(mode).1)
        .unwrap_or_default()
}

/// The whole of the standing pin's details, read where no pin is in hand.
pub(super) fn panel_details_text() -> String {
    pin_state()
        .and_then(|pinned| pinned.pin().map(details_for))
        .unwrap_or_default()
}

/// Open the pin's own themed right-click menu at the point a right-click landed on the panel:
/// the panel's page stands above the pin's rows, drawn and answered by the same road as every
/// other right-click menu a pinned window opens (see `pin_menu::open_pin_menu`).
unsafe fn show_panel_menu(hwnd: HWND, x: i32, y: i32) {
    let owner = panel_owner()
        .filter(|owner| unsafe { IsWindow(*owner) }.as_bool())
        .unwrap_or_else(pinned_window);
    if owner.0.is_null() || !unsafe { IsWindow(owner) }.as_bool() {
        return;
    }
    let (screen_x, screen_y) = client_to_screen(hwnd, x, y);
    unsafe { open_pin_menu(owner, screen_x, screen_y, PinMenuPage::InfoPanel) };
}

/// Extend the panel's selection while the panel holds the pointer for it. The point may be well
/// outside the panel — or away from its text — and it still walks the nearest text place rather
/// than ending the drag or becoming a window move.
unsafe fn panel_selection_drag(lparam: LPARAM) -> bool {
    if !INFO_PANEL_SELECTING.with(|cell| cell.get()) {
        return false;
    }
    let (x, y) = message_point(lparam);
    let at = INFO_PANEL_TEXT.with(|cell| {
        cell.borrow()
            .as_ref()
            .and_then(|lines| nearest_text_position(lines, x, y))
    });
    let Some(at) = at else {
        return true;
    };
    let changed = INFO_PANEL_SELECTION.with(|cell| {
        let mut held = cell.borrow_mut();
        if let Some(selection) = held.as_mut() {
            if selection.caret != at {
                selection.caret = at;
                return true;
            }
        }
        false
    });
    if changed {
        sync();
    }
    true
}

unsafe extern "system" fn info_panel_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match message {
        WM_LBUTTONDOWN => {
            let (x, y) = message_point(lparam);
            unsafe { panel_left_press(hwnd, x, y) };
            return LRESULT(0);
        }
        WM_MOUSEMOVE => {
            if unsafe { panel_selection_drag(lparam) } {
                return LRESULT(0);
            }
        }
        WM_LBUTTONUP => {
            if INFO_PANEL_SELECTING.with(|cell| cell.replace(false)) {
                if unsafe { GetCapture() } == hwnd {
                    let _ = unsafe { ReleaseCapture() };
                }
                return LRESULT(0);
            }
        }
        WM_CAPTURECHANGED => {
            INFO_PANEL_SELECTING.with(|cell| cell.set(false));
            return LRESULT(0);
        }
        WM_RBUTTONDOWN => {
            let (x, y) = message_point(lparam);
            unsafe { show_panel_menu(hwnd, x, y) };
            return LRESULT(0);
        }
        WM_SETCURSOR => {
            let selecting = INFO_PANEL_SELECTING.with(|cell| cell.get());
            let over_text = selecting || panel_cursor_over_text(hwnd);
            let cursor = if over_text { IDC_IBEAM } else { IDC_ARROW };
            if let Ok(cursor) = unsafe { LoadCursorW(None, cursor) } {
                unsafe { SetCursor(cursor) };
            }
            return LRESULT(1);
        }
        _ => {}
    }
    unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
}

/// The popup window, made the first time it is needed and kept: a top-level layered popup owned by
/// the pin whose window it follows, interactive so its text can be selected and its background
/// dragged as the pin's own.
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
        INFO_PANEL_TEXT.with(|cell| {
            *cell.borrow_mut() = None;
        });
        INFO_PANEL_SHOWN_AT.with(|cell| cell.set(None));
        forget_selection();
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
            WS_EX_LAYERED | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW,
            INFO_PANEL_CLASS,
            w!("pin info panel"),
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
    INFO_PANEL_TEXT.with(|cell| {
        *cell.borrow_mut() = None;
    });
    INFO_PANEL_SHOWN_AT.with(|cell| cell.set(None));
    forget_selection();
    let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
    if raw == 0 {
        return;
    }
    let hwnd = HWND(raw as *mut _);
    if unsafe { IsWindow(hwnd) }.as_bool() {
        if unsafe { GetCapture() } == hwnd {
            let _ = unsafe { ReleaseCapture() };
        }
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
    let Some((title, items, detail, dpi)) = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        let title = pin
            .path
            .file_name()
            .map(|name| name.to_string_lossy().to_string())
            .unwrap_or_default();
        let (items, detail) = pin.info.info_panel_facts_in(info_mode);
        Some((title, items, detail, pin.dpi))
    }) else {
        hide();
        return;
    };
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
    let content_up_to_date = INFO_PANEL_PAINTED.with(|cell| {
        cell.borrow()
            .as_ref()
            .is_some_and(|last| last.matches_content(&plan, &context, &palette))
    });
    if !content_up_to_date {
        let lines = if let Some(layout) = layout.as_ref() {
            pin_chrome::info_panel_text_lines(layout, dpi)
        } else {
            pin_chrome::single_line_info_panel_text_lines(
                plan.width.max(1),
                plan.height.max(1),
                dpi,
                &title,
                &detail,
            )
        };
        let changed = INFO_PANEL_TEXT.with(|cell| {
            let mut held = cell.borrow_mut();
            if held.as_ref() == Some(&lines) {
                false
            } else {
                *held = Some(lines);
                true
            }
        });
        if changed {
            forget_selection();
        }
    }
    // A panel that was hidden behind this sync's back keeps no selection: the text it selected
    // was taken off the screen with the panel.
    let visible = unsafe { IsWindowVisible(strip) }.as_bool();
    if !visible {
        forget_selection();
    }
    let selection = INFO_PANEL_SELECTION.with(|cell| *cell.borrow());
    let up_to_date = INFO_PANEL_PAINTED.with(|cell| {
        cell.borrow()
            .as_ref()
            .is_some_and(|last| last.matches(&plan, &context, &palette, selection))
    });
    if !up_to_date || !visible {
        let highlight_rects = INFO_PANEL_TEXT.with(|cell| {
            cell.borrow()
                .as_ref()
                .map(|lines| selection_rects(lines, selection))
                .unwrap_or_default()
        });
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
            pin_chrome::paint_info_panel_selection(surface, &palette, &highlight_rects);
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
            *cell.borrow_mut() = Some(PinInfoPanelPainted::of(
                &plan, &context, &palette, selection,
            ));
        });
    }

    let wanted = PanelPlacement {
        x: plan.x,
        y: plan.y,
        width: plan.width.max(1),
        height: plan.height.max(1),
        topmost: pin_always_on_top(),
    };
    let shown_at = INFO_PANEL_SHOWN_AT.with(|cell| cell.get());
    if !visible || shown_at != Some(wanted) {
        let band = if wanted.topmost {
            HWND_TOPMOST
        } else {
            HWND_NOTOPMOST
        };
        let flags = if visible {
            SWP_NOACTIVATE
        } else {
            SWP_NOACTIVATE | SWP_SHOWWINDOW
        };
        let _ = unsafe {
            SetWindowPos(
                strip,
                band,
                wanted.x,
                wanted.y,
                wanted.width,
                wanted.height,
                flags,
            )
        };
        INFO_PANEL_SHOWN_AT.with(|cell| cell.set(Some(wanted)));
    }
    // The pin's own panel is on screen: the hover's Info Panel strip that stood in for it during
    // the handover can go now without a frame of desktop showing where the panel stands.
    hover_chrome::finish_handover();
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

/// Whether `Ctrl`+`C` has just been pressed for a non-empty selection in the persistent panel.
/// Read from the keyboard the way the text preview's copy is, and only while the pin holds the
/// keyboard (which a press on the panel asks for): a chord pressed in another window must not
/// copy text out of a panel standing behind it.
pub(super) fn copy_requested() -> bool {
    if text_find::is_open() {
        return false;
    }
    let has_selection = INFO_PANEL_SELECTION
        .with(|cell| cell.borrow().is_some_and(|selection| !selection.is_empty()));
    if !has_selection || !pin_is_focused() {
        return false;
    }
    unsafe {
        let control = GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0;
        let just_pressed = GetAsyncKeyState(VK_C.0 as i32) & 1 != 0;
        control && just_pressed
    }
}

/// Put the panel's selected text on the clipboard, answering whether there was anything to copy.
pub(super) fn copy_selection() -> bool {
    let text = INFO_PANEL_TEXT.with(|text_cell| {
        let text = text_cell.borrow();
        let lines = text.as_ref()?;
        let selection = INFO_PANEL_SELECTION.with(|selection_cell| *selection_cell.borrow())?;
        selection_text(lines, selection)
    });
    let Some(text) = text else {
        return false;
    };
    let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
    let panel = HWND(raw as *mut _);
    let hwnd = if raw != 0 && unsafe { IsWindow(panel) }.as_bool() {
        panel
    } else {
        pinned_window()
    };
    unsafe { text_selection::write_clipboard_text(hwnd, &text) }
}

/// Drop any selection the panel holds and paint the highlight away, for a press on the pin's own
/// window: the panel's text is no longer what the hand is on, and a later `Ctrl`+`C` should copy
/// what the pin itself holds rather than a selection left behind on the panel.
pub(super) fn clear_selection() {
    let had_selection = INFO_PANEL_SELECTION.with(|cell| cell.borrow_mut().take().is_some());
    let was_selecting = INFO_PANEL_SELECTING.with(|cell| cell.replace(false));
    if was_selecting {
        let raw = INFO_PANEL_HWND.load(Ordering::SeqCst);
        if raw != 0 {
            let hwnd = HWND(raw as *mut _);
            if unsafe { GetCapture() } == hwnd {
                let _ = unsafe { ReleaseCapture() };
            }
        }
    }
    if had_selection {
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

    fn text_line(text: &str, x: i32, y: i32, cell: i32) -> InfoPanelTextLine {
        let characters = text.chars().count();
        InfoPanelTextLine {
            text: text.to_string(),
            x,
            y,
            width: (characters as i32 * 8).max(1),
            height: cell,
            offsets: (0..=characters as i32).map(|index| index * 8).collect(),
        }
    }

    #[test]
    fn a_press_on_the_panels_text_is_a_text_hit_and_its_padding_and_gaps_are_not() {
        let lines = vec![
            text_line("sample.png", 13, 8, 13),
            text_line("Kind: Image", 13, 26, 13),
        ];
        assert_eq!(
            text_hit(&lines, 14, 10),
            Some(PanelTextPos {
                line: 0,
                character: 0
            })
        );
        assert_eq!(
            text_hit(&lines, 13 + 8 * 3 + 1, 10),
            Some(PanelTextPos {
                line: 0,
                character: 3
            }),
            "a press inside the glyphs picks the nearest character boundary"
        );
        assert_eq!(text_hit(&lines, 2, 10), None, "left padding is background");
        assert_eq!(
            text_hit(&lines, 13 + 80 + 2, 10),
            None,
            "the room beside the text is background"
        );
        assert_eq!(
            text_hit(&lines, 20, 22),
            None,
            "the gap between two lines is background"
        );
        assert_eq!(
            text_hit(&lines, 20, 27).map(|at| at.line),
            Some(1),
            "the next line's glyphs are text"
        );
    }

    #[test]
    fn a_selection_drag_keeps_walking_text_when_the_pointer_leaves_the_text() {
        let lines = vec![
            text_line("Title", 13, 8, 13),
            text_line("Kind: Image", 13, 26, 13),
            text_line("Size: 1.0 KB", 13, 44, 13),
        ];
        let anchor = text_hit(&lines, 13 + 8 * 2, 10).expect("a press on the title's text");
        assert_eq!(
            nearest_text_position(&lines, -500, 10),
            Some(PanelTextPos {
                line: 0,
                character: 0
            }),
            "a pointer left of the text stays at the first character"
        );
        assert_eq!(
            nearest_text_position(&lines, 500, 30),
            Some(PanelTextPos {
                line: 1,
                character: 11
            }),
            "a pointer right of the text ends the line it is level with"
        );
        assert_eq!(
            nearest_text_position(&lines, 13 + 8 * 2, 500),
            Some(PanelTextPos {
                line: 2,
                character: 2
            }),
            "a pointer below the text keeps selecting the last line"
        );
        let caret = nearest_text_position(&lines, 500, 500).expect("the nearest text place");
        let selection = PanelTextSelection { anchor, caret };
        assert_eq!(
            selection_text(&lines, selection).as_deref(),
            Some("tle\r\nKind: Image\r\nSize: 1.0 KB"),
            "the drag begun on text keeps selecting even far away from it"
        );
    }

    #[test]
    fn selection_text_is_ordered_trimmed_and_nothing_for_an_empty_selection() {
        let lines = vec![
            text_line("Title", 13, 8, 13),
            text_line("Kind: Image", 13, 26, 13),
            text_line("Size: 1.0 KB", 13, 44, 13),
        ];
        let forwards = PanelTextSelection {
            anchor: PanelTextPos {
                line: 0,
                character: 2,
            },
            caret: PanelTextPos {
                line: 1,
                character: 4,
            },
        };
        let backwards = PanelTextSelection {
            anchor: forwards.caret,
            caret: forwards.anchor,
        };
        let expected = Some("tle\r\nKind".to_string());
        assert_eq!(selection_text(&lines, forwards), expected);
        assert_eq!(selection_text(&lines, backwards), expected);
        let within = PanelTextSelection {
            anchor: PanelTextPos {
                line: 0,
                character: 1,
            },
            caret: PanelTextPos {
                line: 0,
                character: 4,
            },
        };
        assert_eq!(selection_text(&lines, within).as_deref(), Some("itl"));
        let empty = PanelTextSelection {
            anchor: forwards.anchor,
            caret: forwards.anchor,
        };
        assert_eq!(selection_text(&lines, empty), None);
    }

    #[test]
    fn selection_rects_cover_only_the_selected_characters_of_each_line() {
        let lines = vec![
            text_line("Title", 13, 8, 13),
            text_line("Kind: Image", 13, 26, 13),
        ];
        let selection = PanelTextSelection {
            anchor: PanelTextPos {
                line: 0,
                character: 1,
            },
            caret: PanelTextPos {
                line: 1,
                character: 2,
            },
        };
        let rects = selection_rects(&lines, Some(selection));
        assert_eq!(rects.len(), 2);
        assert_eq!(
            (rects[0].left, rects[0].top, rects[0].right, rects[0].bottom),
            (13 + 8, 8, 13 + 40, 21),
            "the first line is covered from the anchor to its end"
        );
        assert_eq!(
            (rects[1].left, rects[1].top, rects[1].right, rects[1].bottom),
            (13, 26, 13 + 16, 39),
            "the next line is covered from its start to the caret"
        );
        let empty = PanelTextSelection {
            anchor: selection.anchor,
            caret: selection.anchor,
        };
        assert!(selection_rects(&lines, None).is_empty());
        assert!(selection_rects(&lines, Some(empty)).is_empty());
    }

    #[test]
    fn the_panels_text_lines_come_from_the_layout_it_paints() {
        let items = vec!["Kind: Image".to_string(), "Size: 1.0 KB".to_string()];
        let layout = pin_chrome::info_panel_layout(300, 96, "sample.png", &items, 2);
        let lines = pin_chrome::info_panel_text_lines(&layout, 96);
        assert_eq!(lines.len(), layout.lines.len());
        assert_eq!(lines[0].text, "sample.png");
        assert_eq!(
            lines[0].offsets.len(),
            lines[0].text.chars().count() + 1,
            "one boundary column per character and the end"
        );
        assert!(lines[0].width > 0 && lines[0].height > 0);
        let single =
            pin_chrome::single_line_info_panel_text_lines(600, 30, 96, "sample.png", "Kind: Image");
        assert_eq!(single.len(), 1);
        assert_eq!(single[0].text, "sample.png · Kind: Image");
        assert_eq!(
            single[0].offsets.len(),
            single[0].text.chars().count() + 1,
            "the single-line panel is one run of text with every character boundary"
        );
    }
}
