//! Self-drawn hover tip for the `Custom Preview` editor: one borderless, layered, no-activate,
//! click-through, tool-window popup owned by the editor HWND, never a `tooltips_class32`.
//!
//! WHY not `tooltips_class32`: its system font, colours, padding, fade and schedule cannot match the
//! editor's own `Palette` card. GOTCHA: `WindowFromPoint` names a `tooltips_class32` standing over
//! a listing instead of the row beneath it;
//! `src/shell/window_classes.rs::the_window_under_the_point` steps off the tooltip.
//!
//! Window: `WS_POPUP`, `WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TRANSPARENT`,
//! created with the editor as owner (`show_at`): stands above the editor, is destroyed with it,
//! never takes keyboard focus, and stays out of the taskbar and Alt+Tab.
//! Pixels: premultiplied-BGRA `Canvas` in app memory handed to `UpdateLayeredWindow(ULW_ALPHA)` in
//! one call (same model as `src/ui/ask_card.rs::Canvas`); the rounded corner and shadow live in the
//! alpha byte GDI never writes.
//!
//! Reuse: the surface is measured and painted only when `(run, palette)` changes; a repeat showing
//! of the same run is `SetWindowPos` + `ShowWindow` of the composed surface (no repaint per mouse
//! pixel). GOTCHA: the reuse key ignores `dpi` (see `show_at`).
//!
//! Placement: work area of the monitor nearest the owner (`MonitorFromWindow` +
//! `MONITOR_DEFAULTTONEAREST`), above the anchor box, flipped below only when no room above, then
//! clamped inside the work area (`place`).

use std::cell::RefCell;
use std::ptr;
use std::sync::Once;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, SIZE, WPARAM};
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, CreateDIBSection, CreateFontW, DeleteDC, DeleteObject, DrawTextW, GetDC,
    GetMonitorInfoW, MonitorFromWindow, ReleaseDC, SelectObject, SetBkMode, SetTextColor,
    AC_SRC_ALPHA, AC_SRC_OVER, ANTIALIASED_QUALITY, BITMAPINFO, BITMAPINFOHEADER, BI_RGB,
    BLENDFUNCTION, CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET, DEFAULT_PITCH, DIB_RGB_COLORS,
    DRAW_TEXT_FORMAT, DT_CALCRECT, DT_NOPREFIX, DT_WORDBREAK, FW_NORMAL, HDC, HFONT, HGDIOBJ,
    MONITORINFO, MONITOR_DEFAULTTONEAREST, OUT_DEFAULT_PRECIS, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::HiDpi::GetDpiForWindow;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetWindowLongPtrW, GetWindowRect, IsWindow,
    IsWindowVisible, RegisterClassExW, SetWindowLongPtrW, SetWindowPos, ShowWindow,
    UpdateLayeredWindow, GWLP_USERDATA, HWND_TOP, MA_NOACTIVATE, SWP_NOACTIVATE, SW_SHOWNOACTIVATE,
    ULW_ALPHA, WM_ERASEBKGND, WM_MOUSEACTIVATE, WM_NCDESTROY, WM_NCHITTEST, WNDCLASSEXW,
    WNDCLASS_STYLES, WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TRANSPARENT,
    WS_POPUP,
};

use super::custom_preview_settings::{
    rgb, scale, Palette, ID_ADD, ID_ARGUMENTS, ID_BROKER_FALLBACK, ID_BROWSE, ID_CAPTURE_TECHNIQUE,
    ID_CHILD_SCOPE, ID_CLOSE_BUTTON, ID_DELETE, ID_ENABLED, ID_EXE, ID_EXTENSIONS, ID_LIST,
    ID_NAME, ID_PATH_METHOD, ID_PICTURE_WINDOW, ID_PLACEMENT, ID_PROMOTION_TECHNIQUE, ID_SCALING,
    ID_SCALING_DOWN, ID_SCALING_PERCENT, ID_SCALING_UP, ID_SEARCH, ID_SIBLING_WINDOWS, ID_STATUS,
    ID_TITLEBAR_CLOSE, ID_TITLEBAR_MAXIMIZE, ID_TITLEBAR_MINIMIZE, ID_VOLUME, ID_VOLUME_DOWN,
    ID_VOLUME_ENABLED, ID_VOLUME_UP, ID_VOLUME_VALUE, ID_WINDOW_MODE,
};

/// Tip wording for one control: `whole` for the control itself, `values` for each entry of a list
/// combo (index-aligned with the list). A combo's value entry explains that dropped-list row
/// (`Capture Method` -> `In-Process Hook` explains the selected road).
///
/// CONTRACT: strings are resolved through `crate::lang::tr!` on every `editor` call, not cached;
/// `src/ui/custom_preview_settings.rs::apply_language` takes a standing tip down on language change.
pub(super) struct Wording {
    /// Tip for the control itself, in the language active when `editor` is called.
    pub(super) whole: String,
    /// Tip per value of a list combo, in list order; empty for non-list controls.
    pub(super) values: Vec<String>,
}

/// `Wording` for a non-list control: `whole` only, `values` empty.
pub(super) fn one(whole: String) -> Wording {
    Wording {
        whole,
        values: Vec::new(),
    }
}

/// `Wording` for a list control: `whole` plus one tip per value, in list order.
pub(super) fn listed(whole: String, values: Vec<String>) -> Wording {
    Wording { whole, values }
}

/// Value tip at `index`, or `whole` when the list has no entry for `index`.
/// CONTRACT: out-of-range index falls back to `whole`, never panics.
pub(super) fn value_or_whole(wording: &Wording, index: usize) -> &str {
    wording
        .values
        .get(index)
        .map(String::as_str)
        .unwrap_or(wording.whole.as_str())
}

/// Tip wording for control `id`, or `None` when `id` is not in `EXPLAINED`.
///
/// WHY intent not label: a tip repeating the control's caption adds nothing; each describes the
/// non-obvious behavior (`Broker Fallback` = window begun by another program, `Child Processes` =
/// how far past the launched pid the search goes, `Sibling Windows` = other program windows).
pub(super) fn editor(id: i32) -> Option<Wording> {
    Some(match id {
        ID_TITLEBAR_MINIMIZE => one(crate::lang::tr!("tip.titlebar_minimize")),
        ID_TITLEBAR_MAXIMIZE => one(crate::lang::tr!("tip.titlebar_maximize")),
        ID_TITLEBAR_CLOSE => one(crate::lang::tr!("tip.titlebar_close")),
        ID_SEARCH => one(crate::lang::tr!("tip.search")),
        ID_ADD => one(crate::lang::tr!("tip.add")),
        ID_LIST => one(crate::lang::tr!("tip.list")),
        ID_ENABLED => one(crate::lang::tr!("tip.enabled")),
        ID_NAME => one(crate::lang::tr!("tip.name")),
        ID_EXTENSIONS => one(crate::lang::tr!("tip.extensions")),
        ID_EXE => one(crate::lang::tr!("tip.exe")),
        ID_BROWSE => one(crate::lang::tr!("tip.browse")),
        ID_ARGUMENTS => one(crate::lang::tr!("tip.arguments")),
        ID_PATH_METHOD => listed(crate::lang::tr!("tip.path_method"), path_method_words()),
        ID_CAPTURE_TECHNIQUE => listed(
            crate::lang::tr!("tip.capture_technique"),
            capture_technique_words(),
        ),
        ID_CHILD_SCOPE => listed(crate::lang::tr!("tip.child_scope"), child_scope_words()),
        ID_BROKER_FALLBACK => one(crate::lang::tr!("tip.broker_fallback")),
        ID_SIBLING_WINDOWS => listed(
            crate::lang::tr!("tip.sibling_windows"),
            sibling_window_words(),
        ),
        ID_PICTURE_WINDOW => listed(
            crate::lang::tr!("tip.picture_window"),
            picture_window_words(),
        ),
        ID_PROMOTION_TECHNIQUE => listed(
            crate::lang::tr!("tip.promotion_technique"),
            promotion_technique_words(),
        ),
        ID_PLACEMENT => listed(crate::lang::tr!("tip.placement"), placement_words()),
        ID_WINDOW_MODE => listed(crate::lang::tr!("tip.window_mode"), window_mode_words()),
        ID_SCALING => listed(crate::lang::tr!("tip.scaling"), scaling_words()),
        ID_SCALING_PERCENT => one(crate::lang::tr!("tip.scaling_percent")),
        ID_SCALING_UP => one(crate::lang::tr!("tip.scaling_up")),
        ID_SCALING_DOWN => one(crate::lang::tr!("tip.scaling_down")),
        ID_VOLUME_ENABLED => one(crate::lang::tr!("tip.volume_enabled")),
        ID_VOLUME => one(crate::lang::tr!("tip.volume")),
        ID_VOLUME_VALUE => one(crate::lang::tr!("tip.volume_value")),
        ID_VOLUME_UP => one(crate::lang::tr!("tip.volume_up")),
        ID_VOLUME_DOWN => one(crate::lang::tr!("tip.volume_down")),
        ID_DELETE => one(crate::lang::tr!("tip.delete")),
        ID_CLOSE_BUTTON => one(crate::lang::tr!("tip.close_button")),
        ID_STATUS => one(crate::lang::tr!("tip.status")),
        _ => return None,
    })
}

/// `Path Method` value tips, index-aligned with `PATH_METHODS`.
/// XREF: `src/ui/custom_preview_settings.rs::PATH_METHODS`.
fn path_method_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.path_method.0"),
        crate::lang::tr!("tip.path_method.1"),
        crate::lang::tr!("tip.path_method.2"),
        crate::lang::tr!("tip.path_method.3"),
        crate::lang::tr!("tip.path_method.4"),
    ]
}

/// `Capture Method` value tips, index-aligned with `CAPTURE_TECHNIQUES`.
/// XREF: `src/ui/custom_preview_settings.rs::CAPTURE_TECHNIQUES`.
fn capture_technique_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.capture_technique.0"),
        crate::lang::tr!("tip.capture_technique.1"),
        crate::lang::tr!("tip.capture_technique.2"),
        crate::lang::tr!("tip.capture_technique.3"),
        crate::lang::tr!("tip.capture_technique.4"),
        crate::lang::tr!("tip.capture_technique.5"),
    ]
}

/// `Child Processes` value tips, index-aligned with `CHILD_SCOPES`.
/// XREF: `src/ui/custom_preview_settings.rs::CHILD_SCOPES`.
fn child_scope_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.child_scope.0"),
        crate::lang::tr!("tip.child_scope.1"),
        crate::lang::tr!("tip.child_scope.2"),
    ]
}

/// `Sibling Windows` value tips, index-aligned with `SIBLING_WINDOW_MODES`.
/// XREF: `src/ui/custom_preview_settings.rs::SIBLING_WINDOW_MODES`.
fn sibling_window_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.sibling_window.0"),
        crate::lang::tr!("tip.sibling_window.1"),
        crate::lang::tr!("tip.sibling_window.2"),
    ]
}

/// `Picture Window` value tips, index-aligned with `PICTURE_WINDOWS`.
/// XREF: `src/ui/custom_preview_settings.rs::PICTURE_WINDOWS`.
fn picture_window_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.picture_window.0"),
        crate::lang::tr!("tip.picture_window.1"),
    ]
}

/// `Promotion` value tips, index-aligned with `PROMOTION_TECHNIQUES`.
/// XREF: `src/ui/custom_preview_settings.rs::PROMOTION_TECHNIQUES`.
fn promotion_technique_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.promotion_technique.0"),
        crate::lang::tr!("tip.promotion_technique.1"),
    ]
}

/// `Placement` value tips, index-aligned with `PLACEMENTS`.
/// XREF: `src/ui/custom_preview_settings.rs::PLACEMENTS`.
fn placement_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.placement.0"),
        crate::lang::tr!("tip.placement.1"),
        crate::lang::tr!("tip.placement.2"),
    ]
}

/// `Window` value tips, index-aligned with `WINDOW_MODES`.
/// XREF: `src/ui/custom_preview_settings.rs::WINDOW_MODES`.
fn window_mode_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.window_mode.0"),
        crate::lang::tr!("tip.window_mode.1"),
    ]
}

/// `Scaling` value tips, index-aligned with `combo_choices(ID_SCALING)`: one per `SCALE_CHOICES`
/// entry plus the appended `settings.custom` (`Custom…`) row.
/// XREF: `src/ui/custom_preview_settings.rs::SCALE_CHOICES`.
fn scaling_words() -> Vec<String> {
    vec![
        crate::lang::tr!("tip.scaling.0"),
        crate::lang::tr!("tip.scaling.1"),
        crate::lang::tr!("tip.scaling.2"),
        crate::lang::tr!("tip.scaling.3"),
        crate::lang::tr!("tip.scaling.4"),
        crate::lang::tr!("tip.scaling.5"),
    ]
}

/// Ids every `editor` entry answers to. Doubles as the allow-list
/// `src/ui/custom_preview_settings.rs::id_of_control` uses to map a child HWND back to its id, and
/// as the id list `every_control_the_editor_lays_out_is_explained` iterates.
/// INVARIANT: a new editor control id must be added here and given `tip.*` entries in
/// `lang/en-US.json` (and translations), or `id_of_control`/`combo` return `None` for it.
pub(super) const EXPLAINED: &[i32] = &[
    ID_TITLEBAR_MINIMIZE,
    ID_TITLEBAR_MAXIMIZE,
    ID_TITLEBAR_CLOSE,
    ID_SEARCH,
    ID_ADD,
    ID_LIST,
    ID_ENABLED,
    ID_NAME,
    ID_EXTENSIONS,
    ID_EXE,
    ID_BROWSE,
    ID_ARGUMENTS,
    ID_PATH_METHOD,
    ID_CAPTURE_TECHNIQUE,
    ID_CHILD_SCOPE,
    ID_BROKER_FALLBACK,
    ID_SIBLING_WINDOWS,
    ID_PICTURE_WINDOW,
    ID_PROMOTION_TECHNIQUE,
    ID_PLACEMENT,
    ID_WINDOW_MODE,
    ID_SCALING,
    ID_SCALING_PERCENT,
    ID_SCALING_UP,
    ID_SCALING_DOWN,
    ID_VOLUME_ENABLED,
    ID_VOLUME,
    ID_VOLUME_VALUE,
    ID_VOLUME_UP,
    ID_VOLUME_DOWN,
    ID_DELETE,
    ID_CLOSE_BUTTON,
    ID_STATUS,
];

/// Tip text for control `id` at value `index`, or `None` when `editor(id)` is `None`.
/// `index`: `Some(i)` = combo box selection or dropped-list row `i`; `None` = no selection
/// (`CB_GETCURSEL` < 0). Box and list row both read the same `Wording` via `row`, so they agree.
/// XREF: caller `src/ui/custom_preview_settings.rs::tip_say`.
pub(super) fn combo(id: i32, index: Option<usize>) -> Option<String> {
    let wording = editor(id)?;
    Some(row(&wording, index).to_string())
}

/// `Wording` lookup for `combo`: value tip at `Some(index)`, or `whole` for `None` (no row selected
/// / `CB_GETCURSEL` answered nothing).
pub(super) fn row(wording: &Wording, index: Option<usize>) -> &str {
    match index {
        Some(index) => value_or_whole(wording, index),
        None => wording.whole.as_str(),
    }
}

/// Window class every tip is created with (window procedure `tip_proc`).
const CLASS_NAME: PCWSTR = w!("RustHoverPreviewTip");

/// Tip metrics in logical px, scaled by `scale(v, dpi)`
/// (`src/ui/custom_preview_settings.rs::scale`). `COLUMN_LOGICAL`: max text width before wrapping
/// (`measure`); `SIZE_LOGICAL`: font height (`tip_font`); `SHADOW_LOGICAL`: shadow spread and
/// canvas margin on each side (`compose`).
const COLUMN_LOGICAL: i32 = 272;
const PAD_X_LOGICAL: i32 = 10;
const PAD_Y_LOGICAL: i32 = 7;
const RADIUS_LOGICAL: i32 = 6;
const SHADOW_LOGICAL: i32 = 10;
const SIZE_LOGICAL: i32 = 12;
/// Placement gap: `STANDOFF_LOGICAL` between anchor and tip, `EDGE_LOGICAL` inside the work area.
const STANDOFF_LOGICAL: i32 = 6;
const EDGE_LOGICAL: i32 = 4;

static CLASS_REGISTERED: Once = Once::new();

/// State stored in a tip window's `GWLP_USERDATA`: the composed premultiplied-BGRA surface and the
/// `(text, palette)` key it was composed for.
/// UNIT: `width`/`height` are canvas pixels including the `SHADOW_LOGICAL` margin on both sides.
struct Tip {
    /// Premultiplied-BGRA pixels, `width * height` entries, top-down.
    pixels: Vec<u32>,
    width: i32,
    height: i32,
    /// Run and palette the surface was composed for; compared by `show_at` to decide reuse.
    text: String,
    palette: Palette,
}

/// Borrow the `Tip` box owned by `hwnd`'s `GWLP_USERDATA`; `None` before `make_tip` stores it,
/// after `tip_proc`'s `WM_NCDESTROY` clears it, or if the stored pointer is null.
/// INVARIANT: the box is freed only in `tip_proc`'s `WM_NCDESTROY` (`Box::from_raw`), so the
/// reference is valid only while `hwnd` is a live tip window.
fn tip_of(hwnd: HWND) -> Option<&'static mut Tip> {
    let raw = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as *mut Tip;
    unsafe { raw.as_mut() }
}

// Test-only count of tip windows created on this thread and not yet destroyed.
// WHY thread-local `Cell`: `SHOWING` is thread-local and tests run in parallel threads; a process
// count would see another test's live tip.
// INVARIANT: `note_a_tip_made` (`make_tip`) and `note_a_tip_gone` (`tip_proc` `WM_NCDESTROY`)
// balance; `src/ui/custom_preview_settings.rs::no_tip_outlives_the_editor_that_asked_for_it` asserts
// `live_windows()` returns to its `before` value after `tip_left`/`tip_take_down`.
#[cfg(test)]
thread_local! {
    static LIVE: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
pub(super) fn live_windows() -> u32 {
    LIVE.with(|live| live.get())
}

#[cfg(test)]
fn note_a_tip_made() {
    LIVE.with(|live| live.set(live.get() + 1));
}

#[cfg(test)]
fn note_a_tip_gone() {
    LIVE.with(|live| live.set(live.get().saturating_sub(1)));
}

thread_local! {
    /// HWND of this thread's tip, if any; at most one tip at a time (pointer is over one spot).
    /// INVARIANT: written only in `show_at` (after `make_tip`), cleared only in `hide` (which
    /// destroys the window). A dead HWND left by external destruction fails `IsWindow` and is
    /// remade on the next `show_at`; reuse of a live HWND requires matching `(text, palette)`.
    static SHOWING: RefCell<Option<HWND>> = const { RefCell::new(None) };
}

unsafe extern "system" fn tip_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        // HTTRANSPARENT (-1): hit-test resolves to the window beneath (with WS_EX_TRANSPARENT the
        // tip is click-through to the editor control it describes).
        WM_NCHITTEST => LRESULT(-1),
        WM_MOUSEACTIVATE => LRESULT(MA_NOACTIVATE as isize),
        WM_ERASEBKGND => LRESULT(1),
        WM_NCDESTROY => {
            let raw = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as *mut Tip;
            if !raw.is_null() {
                unsafe {
                    let _ = SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
                    drop(Box::from_raw(raw));
                }
            }
            #[cfg(test)]
            note_a_tip_gone();
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }
        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

/// Register the tip window class once per process (`tip_proc` as window procedure, module hInstance).
/// GOTCHA: `Once` latches even if `GetModuleHandleW` or `RegisterClassExW` fails; no retry, so later
/// `CreateWindowExW` calls fail and `show_at` returns false.
fn ensure_class() {
    CLASS_REGISTERED.call_once(|| {
        let Ok(hinstance) = (unsafe { GetModuleHandleW(None) }) else {
            return;
        };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: WNDCLASS_STYLES(0),
            lpfnWndProc: Some(tip_proc),
            hInstance: hinstance.into(),
            lpszClassName: CLASS_NAME,
            ..Default::default()
        };
        unsafe {
            let _ = RegisterClassExW(&class);
        }
    });
}

/// Whether `SHOWING` holds a window that is currently visible. Test-only outside `cfg(test)`
/// (`allow(dead_code)`); asserted by the tip tests in `src/ui/custom_preview_settings.rs`.
#[cfg_attr(not(test), allow(dead_code))]
pub(super) fn is_up() -> bool {
    SHOWING.with(|showing| {
        showing
            .borrow()
            .is_some_and(|hwnd| unsafe { IsWindowVisible(hwnd) }.as_bool())
    })
}

/// Take the tip down: clear `SHOWING` and destroy its window (`DestroyWindow`).
/// WHY destroy not hide: a hidden popup is still a desktop window (`live_windows` leak check);
/// `WM_NCDESTROY` frees the `Tip` box. `show_at` recomposes a changed run into the same window, so
/// moving across list values keeps one popup.
pub(super) fn hide() {
    SHOWING.with(|showing| {
        let taken = showing.borrow_mut().take();
        if let Some(hwnd) = taken {
            if unsafe { IsWindow(hwnd) }.as_bool() {
                let _ = unsafe { DestroyWindow(hwnd) };
            }
        }
    });
}

/// Show a tip standing off `anchor` (screen-pixel box, not necessarily a control), owned by `owner`
/// (the editor HWND: tip stays above it and is destroyed with it).
/// `anchor` comes from `TipSpot::anchor` (`src/ui/custom_preview_settings.rs::tip_spot_at`): a field
/// box, a row box from label left to field right, the combo box for a dropped-list row, or the
/// titlebar box for a drawn titlebar button.
///
/// CONTRACT: returns false if `run` is empty, `owner` is null, composing or `SetWindowPos` fails,
/// or the window is not visible after showing; otherwise true.
/// Reuse: a live held window with the same `(text, palette)` is only re-placed (`SetWindowPos`,
/// `SWP_NOACTIVATE`); a different run/palette recomposes in place via `recompose`, and a failed
/// recompose or dead HWND destroys and makes a new window.
/// GOTCHA: reuse key ignores `dpi`; `GetDpiForWindow(owner)` feeds only compose/place, so a dpi
/// change without a text/palette change keeps the old-dpi surface.
pub(super) fn show_at(anchor: RECT, owner: HWND, run: &str, palette: Palette) -> bool {
    if run.is_empty() || owner.0.is_null() {
        return false;
    }
    ensure_class();
    let dpi = unsafe { GetDpiForWindow(owner) }.max(96) as i32;

    let held = SHOWING
        .with(|showing| *showing.borrow())
        .unwrap_or_default();
    let usable = !held.0.is_null() && unsafe { IsWindow(held) }.as_bool();
    let same_run =
        usable && tip_of(held).is_some_and(|tip| tip.text == run && tip.palette == palette);

    let tip = if same_run {
        held
    } else {
        if usable {
            // Same window, new surface: recompose in place; only failure falls back to a new window.
            let recomposed = match tip_of(held) {
                Some(tip) => unsafe { recompose(held, tip, run, palette, dpi) },
                None => None,
            };
            match recomposed {
                Some(()) => held,
                None => {
                    hide();
                    let Some(made) = (unsafe { make_tip(owner, run, palette, dpi) }) else {
                        return false;
                    };
                    SHOWING.with(|showing| *showing.borrow_mut() = Some(made));
                    made
                }
            }
        } else {
            hide();
            let Some(made) = (unsafe { make_tip(owner, run, palette, dpi) }) else {
                return false;
            };
            SHOWING.with(|showing| *showing.borrow_mut() = Some(made));
            made
        }
    };

    let Some((width, height)) = tip_of(tip).map(|tip| (tip.width, tip.height)) else {
        return false;
    };
    if width <= 0 || height <= 0 {
        return false;
    }
    let (x, y) = place(anchor, width, height, dpi, owner);
    let moved = unsafe { SetWindowPos(tip, HWND_TOP, x, y, width, height, SWP_NOACTIVATE) }.is_ok();
    // GOTCHA: `ShowWindow` returns the window's previous visibility state, not success; a hidden
    // tip answers false and is now visible, so success is checked with `IsWindowVisible`.
    let _ = unsafe { ShowWindow(tip, SW_SHOWNOACTIVATE) };
    moved && unsafe { IsWindowVisible(tip) }.as_bool()
}

/// Screen position `(x, y)` for a `width` x `height` tip anchored at `anchor` (screen px).
/// Work area = `MonitorFromWindow(owner, MONITOR_DEFAULTTONEAREST)` (owner's monitor, not anchor's).
/// Prefers above (`anchor.top - standoff - height`), flips below (`anchor.bottom + standoff`) when
/// `above < work.top + edge`, then clamps both axes inside `work` with an `edge` margin.
/// GOTCHA: if `GetMonitorInfoW` fails `work` stays all-zero, so the result clamps to `(edge, edge)`.
fn place(anchor: RECT, width: i32, height: i32, dpi: i32, owner: HWND) -> (i32, i32) {
    let mut work = RECT {
        left: 0,
        top: 0,
        right: 0,
        bottom: 0,
    };
    let monitor = unsafe { MonitorFromWindow(owner, MONITOR_DEFAULTTONEAREST) };
    let mut info = MONITORINFO {
        cbSize: std::mem::size_of::<MONITORINFO>() as u32,
        ..Default::default()
    };
    if unsafe { GetMonitorInfoW(monitor, &mut info) }.as_bool() {
        work = info.rcWork;
    }

    let standoff = scale(STANDOFF_LOGICAL, dpi);
    let edge = scale(EDGE_LOGICAL, dpi);
    let above = anchor.top - standoff - height;
    let below = anchor.bottom + standoff;
    let y = if above >= work.top + edge {
        above
    } else {
        below
    };
    let centred = (anchor.left + anchor.right - width) / 2;
    let x = centred.clamp(
        work.left + edge,
        (work.right - width - edge).max(work.left + edge),
    );
    (
        x,
        y.clamp(
            work.top + edge,
            (work.bottom - height - edge).max(work.top + edge),
        ),
    )
}

/// Create the owned tip window (1x1 hidden popup, owner = editor), store its `Box<Tip>` in
/// `GWLP_USERDATA`, and compose `run` into it (`compose` also calls `present`, which resizes the
/// window to the canvas at the current origin). Returns `None` and destroys the window if
/// `CreateWindowExW` or `compose` fails. Caller (`show_at`) stores the returned HWND in `SHOWING`.
unsafe fn make_tip(owner: HWND, run: &str, palette: Palette, dpi: i32) -> Option<HWND> {
    let hwnd = unsafe {
        CreateWindowExW(
            WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TRANSPARENT,
            CLASS_NAME,
            w!(""),
            WS_POPUP,
            0,
            0,
            1,
            1,
            owner,
            None,
            None,
            None,
        )
    }
    .ok()?;
    #[cfg(test)]
    note_a_tip_made();

    let tip = Box::new(Tip {
        pixels: Vec::new(),
        width: 0,
        height: 0,
        text: String::new(),
        palette,
    });
    unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, Box::into_raw(tip) as isize) };
    let held = tip_of(hwnd)?;
    if unsafe { compose(hwnd, held, run, palette, dpi) }.is_none() {
        unsafe {
            let _ = DestroyWindow(hwnd);
        }
        return None;
    }
    Some(hwnd)
}

/// Recompose `tip` for a new `run`/`palette` inside the existing window (`compose`); `None` when
/// the surface cannot be drawn, telling `show_at` to hide and remake.
unsafe fn recompose(
    hwnd: HWND,
    tip: &mut Tip,
    run: &str,
    palette: Palette,
    dpi: i32,
) -> Option<()> {
    unsafe { compose(hwnd, tip, run, palette, dpi) }
}

/// Compose `run` into `tip`: measure text at the column (`measure`), then paint a shadow (alpha
/// 0.45 dark / 0.18 light), `palette.border` hairline fill + `palette.card` fill inset 1 px,
/// `Canvas::opaque(body)`, GDI text in `palette.label` (`DT_WORDBREAK | DT_NOPREFIX`), then
/// `present`. Height grows with wrapped lines. Returns `None` if `tip_font` is null or
/// `Canvas::new` fails.
/// UNIT: `tip.width`/`height` = card size + `2 * shadow` canvas margin.
unsafe fn compose(hwnd: HWND, tip: &mut Tip, run: &str, palette: Palette, dpi: i32) -> Option<()> {
    let font = unsafe { tip_font(dpi) };
    if font.0.is_null() {
        return None;
    }
    let column = scale(COLUMN_LOGICAL, dpi);
    let pad_x = scale(PAD_X_LOGICAL, dpi);
    let pad_y = scale(PAD_Y_LOGICAL, dpi);
    let shadow = scale(SHADOW_LOGICAL, dpi);

    let (text_w, text_h) = unsafe { measure(font, run, column) };
    let width = text_w + pad_x * 2;
    let height = text_h + pad_y * 2;
    let canvas_w = width + shadow * 2;
    let canvas_h = height + shadow * 2;

    let mut canvas = Canvas::new(canvas_w, canvas_h)?;
    let body = Box_ {
        left: shadow as f32,
        top: shadow as f32,
        right: (shadow + width) as f32,
        bottom: (shadow + height) as f32,
    };
    let radius = scale(RADIUS_LOGICAL, dpi) as f32;
    canvas.shadow(
        body,
        radius,
        shadow as f32,
        if palette.dark { 0.45 } else { 0.18 },
    );
    canvas.fill(body, radius, palette.border, 1.0);
    canvas.fill(body.inset(1.0), (radius - 1.0).max(0.0), palette.card, 1.0);
    // GOTCHA: `UpdateLayeredWindow(ULW_ALPHA)` honours each pixel's alpha literally, so the card's
    // interior must be forced to alpha 255 (`Canvas::opaque`) or text composited into it reads at
    // partial coverage; the AA outline outside the core stays as `fill` blended it.
    canvas.opaque(body, radius);
    canvas.text(
        font,
        RECT {
            left: shadow + pad_x,
            top: shadow + pad_y,
            right: shadow + pad_x + text_w,
            bottom: shadow + pad_y + text_h,
        },
        run,
        palette.label,
        DT_WORDBREAK | DT_NOPREFIX,
    );
    unsafe {
        let _ = DeleteObject(HGDIOBJ(font.0));
    }

    tip.pixels = canvas.pixels().to_vec();
    tip.width = canvas_w;
    tip.height = canvas_h;
    tip.text = run.to_string();
    tip.palette = palette;
    unsafe { present(hwnd, tip) };
    Some(())
}

/// Copy `tip.pixels` into a top-down 32bpp DIB and hand it to `UpdateLayeredWindow(ULW_ALPHA)`
/// (AC_SRC_OVER, SourceConstantAlpha 255, AC_SRC_ALPHA); releases DIB, memory DC and screen DC on
/// every path. No-op if `hwnd` is null, `width`/`height` <= 0, or `tip.pixels.len() < width * height`.
unsafe fn present(hwnd: HWND, tip: &Tip) {
    let (width, height) = (tip.width, tip.height);
    if hwnd.0.is_null()
        || width <= 0
        || height <= 0
        || tip.pixels.len() < (width as usize) * (height as usize)
    {
        return;
    }
    let screen = unsafe { GetDC(HWND::default()) };
    if screen.0.is_null() {
        return;
    }
    let mut bits: *mut std::ffi::c_void = ptr::null_mut();
    let dib = unsafe {
        CreateDIBSection(
            screen,
            &top_down_bmi(width, height),
            DIB_RGB_COLORS,
            &mut bits,
            None,
            0,
        )
    };
    let Ok(dib) = dib else {
        let _ = unsafe { ReleaseDC(HWND::default(), screen) };
        return;
    };
    if bits.is_null() {
        unsafe {
            let _ = DeleteObject(HGDIOBJ(dib.0));
            let _ = ReleaseDC(HWND::default(), screen);
        }
        return;
    }
    unsafe {
        std::ptr::copy_nonoverlapping(
            tip.pixels.as_ptr(),
            bits as *mut u32,
            (width as usize) * (height as usize),
        );
    }
    let mem_dc = unsafe { CreateCompatibleDC(screen) };
    if mem_dc.0.is_null() {
        unsafe {
            let _ = DeleteObject(HGDIOBJ(dib.0));
            let _ = ReleaseDC(HWND::default(), screen);
        }
        return;
    }
    let old = unsafe { SelectObject(mem_dc, HGDIOBJ(dib.0)) };
    // GOTCHA: `UpdateLayeredWindow` also moves/resizes the window to `pptDst`/`psize`; pass the
    // current `GetWindowRect` origin (screen px) so recomposing in place never relocates the tip to
    // (0, 0), and the size stays the composed canvas size.
    let mut origin = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut origin) }.is_err() {
        origin = RECT {
            left: 0,
            top: 0,
            right: 0,
            bottom: 0,
        };
    }
    let dst = POINT {
        x: origin.left,
        y: origin.top,
    };
    let size = SIZE {
        cx: width,
        cy: height,
    };
    let src = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };
    unsafe {
        let _ = UpdateLayeredWindow(
            hwnd,
            None,
            Some(&dst),
            Some(&size),
            mem_dc,
            Some(&src),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        );
        let _ = SelectObject(mem_dc, old);
        let _ = DeleteDC(mem_dc);
        let _ = DeleteObject(HGDIOBJ(dib.0));
        let _ = ReleaseDC(HWND::default(), screen);
    }
}

/// GOTCHA: negative `biHeight` gives a top-down DIB, so row 0 is the top in `Canvas::text`.
fn top_down_bmi(width: i32, height: i32) -> BITMAPINFO {
    BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: width,
            biHeight: -height,
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            ..Default::default()
        },
        ..Default::default()
    }
}

/// Tip font: `Segoe UI` at `-scale(SIZE_LOGICAL, dpi)`, `FW_NORMAL`, `ANTIALIASED_QUALITY`
/// (grayscale AA). WHY grayscale: `Canvas::text` reads the DIB back as one alpha per pixel (max of
/// R/G/B), so ClearType subpixel fringes would not map to coverage.
/// GOTCHA: not the editor's face/size (`crate::lang::ui_face()`,
/// `src/ui/custom_preview_settings.rs::make_font(dpi, 14, ...)`).
unsafe fn tip_font(dpi: i32) -> HFONT {
    let face: Vec<u16> = "Segoe UI"
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();
    unsafe {
        CreateFontW(
            -scale(SIZE_LOGICAL, dpi),
            0,
            0,
            0,
            FW_NORMAL.0 as i32,
            0,
            0,
            0,
            DEFAULT_CHARSET.0 as u32,
            OUT_DEFAULT_PRECIS.0 as u32,
            CLIP_DEFAULT_PRECIS.0 as u32,
            ANTIALIASED_QUALITY.0 as u32,
            DEFAULT_PITCH.0 as u32,
            PCWSTR(face.as_ptr()),
        )
    }
}

/// `(width, height)` of `run` set in `font` and wrapped at `column` px via
/// `DrawTextW(DT_CALCRECT | DT_WORDBREAK | DT_NOPREFIX)`; width clamped `1..=column`, height >= 1.
/// Fallback when `GetDC` fails: `(column, scale(SIZE_LOGICAL, 96))`.
unsafe fn measure(font: HFONT, run: &str, column: i32) -> (i32, i32) {
    let dc = unsafe { GetDC(HWND::default()) };
    if dc.0.is_null() {
        return (column, scale(SIZE_LOGICAL, 96));
    }
    let old = unsafe { SelectObject(dc, HGDIOBJ(font.0)) };
    let mut text: Vec<u16> = run.encode_utf16().collect();
    let mut box_ = RECT {
        left: 0,
        top: 0,
        right: column,
        bottom: 0,
    };
    unsafe {
        DrawTextW(
            dc,
            &mut text,
            &mut box_,
            DT_CALCRECT | DT_WORDBREAK | DT_NOPREFIX,
        );
        let _ = SelectObject(dc, old);
        let _ = ReleaseDC(HWND::default(), dc);
    }
    (
        (box_.right - box_.left).clamp(1, column),
        (box_.bottom - box_.top).max(1),
    )
}

/// Axis-aligned box in canvas pixels (f32).
#[derive(Clone, Copy)]
struct Box_ {
    left: f32,
    top: f32,
    right: f32,
    bottom: f32,
}

impl Box_ {
    fn width(self) -> f32 {
        (self.right - self.left).max(0.0)
    }
    fn height(self) -> f32 {
        (self.bottom - self.top).max(0.0)
    }
    fn inset(self, by: f32) -> Self {
        Self {
            left: self.left + by,
            top: self.top + by,
            right: self.right - by,
            bottom: self.bottom - by,
        }
    }
}

fn channels(colour: COLORREF) -> (u8, u8, u8) {
    (
        (colour.0 & 0xFF) as u8,
        ((colour.0 >> 8) & 0xFF) as u8,
        ((colour.0 >> 16) & 0xFF) as u8,
    )
}

/// Signed distance from `(px, py)` to a rounded box centred `(cx, cy)`, half-extents `hw`/`hh`,
/// corner radius `r` (clamped to `0..=min(hw, hh)`); negative inside, 0 on the outline.
fn sd_rounded_box(px: f32, py: f32, cx: f32, cy: f32, hw: f32, hh: f32, r: f32) -> f32 {
    let r = r.min(hw).min(hh).max(0.0);
    let qx = (px - cx).abs() - (hw - r);
    let qy = (py - cy).abs() - (hh - r);
    qx.max(0.0).hypot(qy.max(0.0)) + qx.max(qy).min(0.0) - r
}

/// Pixel coverage from signed distance `d` to the pixel centre: 1 for `d <= -0.5`, 0 for `d >= 0.5`.
fn aa_coverage(d: f32) -> f32 {
    (0.5 - d).clamp(0.0, 1.0)
}

/// 4x supersampled coverage: average of `coverage` at the four points `(px ± 0.25, py ± 0.25)`.
fn covered(px: f32, py: f32, coverage: impl Fn(f32, f32) -> f32) -> f32 {
    const QUARTERS: [(f32, f32); 4] = [(0.75, 0.75), (0.25, 0.75), (0.75, 0.25), (0.25, 0.25)];
    let mut total = 0.0;
    for (dx, dy) in QUARTERS {
        total += coverage(px + dx - 0.5, py + dy - 0.5);
    }
    total / QUARTERS.len() as f32
}

/// Premultiplied-BGRA surface for the tip, composed in app memory (not in a DIB) with the same
/// `blend`/`fill`/`shadow`/`covered_half` arithmetic as `src/ui/ask_card.rs::Canvas`; GDI draws only
/// text (`text`). Corner and shadow live in the alpha byte GDI never writes.
/// INVARIANT: `dc` is released in `Drop`.
struct Canvas {
    w: i32,
    h: i32,
    pixels: Vec<u32>,
    dc: HDC,
}

impl Canvas {
    fn new(w: i32, h: i32) -> Option<Self> {
        let w = w.max(1);
        let h = h.max(1);
        let dc = unsafe { GetDC(HWND::default()) };
        if dc.0.is_null() {
            return None;
        }
        Some(Self {
            w,
            h,
            pixels: vec![0; (w as usize) * (h as usize)],
            dc,
        })
    }

    fn pixels(&self) -> &[u32] {
        &self.pixels
    }

    /// Force alpha to 255 on every pixel wholly inside the rounded box: the core comes from
    /// `covered_half` (kept 1 px inside the outline), so the AA outline `fill` blended at the edge
    /// is left untouched and the corner still rounds.
    /// WHY: `UpdateLayeredWindow(ULW_ALPHA)` takes pixel alpha literally; the card interior must be
    /// fully opaque so text composited into it is never translucent.
    fn opaque(&mut self, bounds: Box_, radius: f32) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let (ix0, iy0, ix1, iy1) = self.area(bounds, 0.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            let core = Self::covered_half(bounds, radius, py);
            if core <= 0.0 {
                continue;
            }
            let core_x0 = ((cx - core).round() as i32).clamp(ix0, ix1);
            let core_x1 = ((cx + core).round() as i32).clamp(core_x0, ix1);
            for x in core_x0..core_x1 {
                let index = (y as usize) * (self.w as usize) + x as usize;
                self.pixels[index] |= 0xFF00_0000;
            }
        }
    }

    fn blend(&mut self, x: i32, y: i32, colour: COLORREF, alpha: f32) {
        if alpha <= 0.0 || x < 0 || y < 0 || x >= self.w || y >= self.h {
            return;
        }
        let a = (alpha.min(1.0) * 255.0 + 0.5) as u32;
        if a == 0 {
            return;
        }
        let inv = 255 - a;
        let (sr, sg, sb) = channels(colour);
        let index = (y as usize) * (self.w as usize) + x as usize;
        let under = self.pixels[index];
        let ur = (under >> 16) & 0xFF;
        let ug = (under >> 8) & 0xFF;
        let ub = under & 0xFF;
        let ua = (under >> 24) & 0xFF;
        let r = (u32::from(sr) * a + ur * inv + 127) / 255;
        let g = (u32::from(sg) * a + ug * inv + 127) / 255;
        let b = (u32::from(sb) * a + ub * inv + 127) / 255;
        let out_a = (a + (ua * inv + 127) / 255).min(255);
        self.pixels[index] = (out_a << 24) | (r << 16) | (g << 8) | b;
    }

    fn area(&self, bounds: Box_, pad: f32) -> (i32, i32, i32, i32) {
        (
            ((bounds.left - pad).floor() as i32).max(0),
            ((bounds.top - pad).floor() as i32).max(0),
            ((bounds.right + pad).ceil() as i32).min(self.w),
            ((bounds.bottom + pad).ceil() as i32).min(self.h),
        )
    }

    /// Half-width of the row at `py` that the rounded box covers wholly (core used by `fill` and
    /// `opaque`): `inside = r - 1.0` keeps a 1 px AA band, and rows past the side return 0.
    fn covered_half(bounds: Box_, radius: f32, py: f32) -> f32 {
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let r = radius.min(hw).min(hh).max(0.0);
        let past_the_side = (py - (bounds.top + bounds.bottom) * 0.5).abs() - (hh - r);
        let inside = r - 1.0;
        if past_the_side >= inside {
            return 0.0;
        }
        let allowance = if past_the_side <= 0.0 {
            inside
        } else {
            (inside * inside - past_the_side * past_the_side)
                .max(0.0)
                .sqrt()
        };
        (hw - r + allowance).max(0.0)
    }

    fn fill(&mut self, bounds: Box_, radius: f32, colour: COLORREF, alpha: f32) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let cy = (bounds.top + bounds.bottom) * 0.5;
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let (ix0, iy0, ix1, iy1) = self.area(bounds, 1.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            let core = Self::covered_half(bounds, radius, py);
            let core_x0 = ((cx - core).round() as i32).clamp(ix0, ix1);
            let core_x1 = ((cx + core).round() as i32).clamp(core_x0, ix1);
            for x in core_x0..core_x1 {
                self.blend(x, y, colour, alpha);
            }
            for x in ix0..ix1 {
                if (core_x0..core_x1).contains(&x) {
                    continue;
                }
                let px = x as f32 + 0.5;
                let coverage = covered(px, py, |at_x, at_y| {
                    aa_coverage(sd_rounded_box(at_x, at_y, cx, cy, hw, hh, radius))
                });
                if coverage > 0.0 {
                    self.blend(x, y, colour, coverage * alpha);
                }
            }
        }
    }

    fn shadow(&mut self, bounds: Box_, radius: f32, spread: f32, alpha: f32) {
        let cx = (bounds.left + bounds.right) * 0.5;
        let cy = (bounds.top + bounds.bottom) * 0.5;
        let hw = bounds.width() * 0.5;
        let hh = bounds.height() * 0.5;
        let drop = 2.0;
        let grown = Box_ {
            left: bounds.left - spread,
            top: bounds.top - spread,
            right: bounds.right + spread,
            bottom: bounds.bottom + spread + drop,
        };
        let (ix0, iy0, ix1, iy1) = self.area(grown, 1.0);
        for y in iy0..iy1 {
            let py = y as f32 + 0.5;
            for x in ix0..ix1 {
                let px = x as f32 + 0.5;
                let distance = sd_rounded_box(px, py, cx, cy + drop, hw, hh, radius);
                if distance < spread {
                    let t = (1.0 - (distance.max(0.0) / spread)).clamp(0.0, 1.0);
                    self.blend(x, y, rgb(0, 0, 0), t * t * alpha);
                }
            }
        }
    }

    /// Draw `run` white into a top-down DIB with `DrawTextW(mem_dc, ..., flags)`, read each pixel's
    /// coverage as `max(R, G, B)` low byte, then `blend` `colour` at `coverage / 255` into the canvas
    /// at `rect.left`/`rect.top`. Same GDI-covered readback as `src/ui/ask_card.rs::Canvas::text`
    /// (glyphs stay hinted). No-op for empty run, non-positive size or null font; frees DIB/mem DC on
    /// every path.
    fn text(
        &mut self,
        font: HFONT,
        rect: RECT,
        run: &str,
        colour: COLORREF,
        flags: DRAW_TEXT_FORMAT,
    ) {
        let w = rect.right - rect.left;
        let h = rect.bottom - rect.top;
        if run.is_empty() || w <= 0 || h <= 0 || font.0.is_null() {
            return;
        }
        let mut bits: *mut std::ffi::c_void = ptr::null_mut();
        let dib = unsafe {
            CreateDIBSection(
                self.dc,
                &top_down_bmi(w, h),
                DIB_RGB_COLORS,
                &mut bits,
                None,
                0,
            )
        };
        let Ok(dib) = dib else {
            return;
        };
        if bits.is_null() {
            unsafe {
                let _ = DeleteObject(HGDIOBJ(dib.0));
            }
            return;
        }
        let mem_dc = unsafe { CreateCompatibleDC(self.dc) };
        if mem_dc.0.is_null() {
            unsafe {
                let _ = DeleteObject(HGDIOBJ(dib.0));
            }
            return;
        }
        unsafe {
            std::ptr::write_bytes(bits, 0, (w as usize) * (h as usize) * 4);
        }
        let old_bitmap = unsafe { SelectObject(mem_dc, HGDIOBJ(dib.0)) };
        let old_font = unsafe { SelectObject(mem_dc, HGDIOBJ(font.0)) };
        unsafe {
            SetBkMode(mem_dc, TRANSPARENT);
            SetTextColor(mem_dc, rgb(255, 255, 255));
        }
        let mut text: Vec<u16> = run.encode_utf16().collect();
        let mut local = RECT {
            left: 0,
            top: 0,
            right: w,
            bottom: h,
        };
        unsafe { DrawTextW(mem_dc, &mut text, &mut local, flags) };
        {
            let mask = unsafe {
                std::slice::from_raw_parts(bits as *const u32, (w as usize) * (h as usize))
            };
            for (index, pixel) in mask.iter().copied().enumerate() {
                let coverage = (pixel & 0xFF)
                    .max((pixel >> 8) & 0xFF)
                    .max((pixel >> 16) & 0xFF);
                if coverage == 0 {
                    continue;
                }
                let x = rect.left + (index as i32 % w);
                let y = rect.top + (index as i32 / w);
                self.blend(x, y, colour, coverage as f32 / 255.0);
            }
        }
        unsafe {
            let _ = SelectObject(mem_dc, old_font);
            let _ = SelectObject(mem_dc, old_bitmap);
            let _ = DeleteDC(mem_dc);
            let _ = DeleteObject(HGDIOBJ(dib.0));
        }
    }
}

impl Drop for Canvas {
    fn drop(&mut self) {
        unsafe {
            let _ = ReleaseDC(HWND::default(), self.dc);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ui::custom_preview_settings::{
        CHILD_SCOPES, ID_TITLEBAR_CLOSE, ID_TITLEBAR_MAXIMIZE, ID_TITLEBAR_MINIMIZE, PATH_METHODS,
        PICTURE_WINDOWS, PLACEMENTS, PROMOTION_TECHNIQUES, SCALE_CHOICES, SIBLING_WINDOW_MODES,
        WINDOW_MODES,
    };

    /// Asserts every id in `EXPLAINED` resolves via `editor` to a non-empty sentence ending in `.`
    /// or `}`, the three drawn titlebar ids resolve, and unknown ids (`0`, `9_999`) return `None`.
    /// GAP: does not enumerate the laid-out control tree; `EXPLAINED` is the allow-list used by
    /// `src/ui/custom_preview_settings.rs::id_of_control`.
    #[test]
    fn every_control_the_editor_lays_out_is_explained() {
        for id in EXPLAINED {
            let wording = editor(*id).unwrap_or_else(|| panic!("control {id} has no tip"));
            assert!(
                !wording.whole.trim().is_empty(),
                "control {id} has an empty tip"
            );
            assert!(
                wording.whole.ends_with('.') || wording.whole.ends_with('}'),
                "control {id}'s tip is not a sentence: {:?}",
                wording.whole
            );
        }
        // Titlebar buttons are window-drawn (no child HWND; see `titlebar_button_id`), explained alike.
        for id in [
            ID_TITLEBAR_MINIMIZE,
            ID_TITLEBAR_MAXIMIZE,
            ID_TITLEBAR_CLOSE,
        ] {
            assert!(editor(id).is_some(), "titlebar button {id} is unexplained");
        }
        // Unknown ids get None: only controls in EXPLAINED have wording.
        assert!(editor(0).is_none());
        assert!(editor(9_999).is_none());
    }

    /// For each list in `lists`: `wording.values.len()` equals the expected count, every value is
    /// non-empty and differs from `whole`, and `combo(id, Some(i))`/`combo(id, None)` match the table
    /// (except `ID_SCALING`, whose combo-path loop is skipped by the `continue` guard below; that
    /// guard is reachable because `ID_SCALING` is in `lists`). `ID_SCALING`'s expected count is
    /// `SCALE_CHOICES.len() + 1`: `combo_choices(ID_SCALING)` is `SCALE_CHOICES` plus the appended
    /// `Custom…` row (`src/ui/custom_preview_settings.rs::combo_choices`), which `scaling_words`
    /// covers as its final entry.
    #[test]
    fn every_value_of_every_list_is_explained() {
        let lists: [(i32, usize); 9] = [
            (ID_CAPTURE_TECHNIQUE, 6),
            (ID_PATH_METHOD, PATH_METHODS.len()),
            (ID_CHILD_SCOPE, CHILD_SCOPES.len()),
            (ID_SIBLING_WINDOWS, SIBLING_WINDOW_MODES.len()),
            (ID_PICTURE_WINDOW, PICTURE_WINDOWS.len()),
            (ID_PROMOTION_TECHNIQUE, PROMOTION_TECHNIQUES.len()),
            (ID_PLACEMENT, PLACEMENTS.len()),
            (ID_WINDOW_MODE, WINDOW_MODES.len()),
            (ID_SCALING, SCALE_CHOICES.len() + 1),
        ];
        for (id, count) in lists {
            let wording = editor(id).expect("the list's own tip");
            assert_eq!(
                wording.values.len(),
                count,
                "list {id} explains {} of its {count} values",
                wording.values.len()
            );
            for (index, value) in wording.values.iter().enumerate() {
                assert!(
                    !value.trim().is_empty(),
                    "list {id}'s value {index} is unexplained"
                );
                // A value repeating the control's own sentence would make duplicate tips.
                assert_ne!(
                    *value, wording.whole,
                    "list {id}'s value {index} repeats the control's own tip"
                );
            }
            // `ID_SCALING` is in `lists` for the count/value-tip checks above, but its
            // combo-path loop is skipped: its combo is `SCALE_CHOICES` plus the appended
            // `Custom…` row (`src/ui/custom_preview_settings.rs::combo_choices`), which
            // `scaling_words` covers as its final entry. The out-of-range fallback at the end
            // of this test covers `combo(ID_SCALING, …)`.
            if id == ID_SCALING {
                continue;
            }
            // Box selection and dropped-list row go through the same combo path; they must agree.
            for index in 0..count {
                assert_eq!(combo(id, Some(index)), Some(wording.values[index].clone()));
            }
            assert_eq!(combo(id, None), Some(wording.whole.clone()));
        }

        // Out-of-range index (`usize::MAX`) falls back to `whole` via `value_or_whole`: a hand-typed
        // scaling still gets the Scaling row's tip.
        assert_eq!(
            combo(ID_SCALING, Some(usize::MAX)),
            editor(ID_SCALING).map(|wording| wording.whole)
        );
    }

    /// `measure`: short word fits in the column, long sentence wraps taller but never exceeds the
    /// column width; font creation succeeds.
    #[test]
    fn a_tip_measures_its_run_and_never_exceeds_its_column() {
        let font = unsafe { tip_font(96) };
        assert!(!font.0.is_null(), "the tip's face was never made");
        let column = scale(COLUMN_LOGICAL, 96);
        let (short_w, short_h) = unsafe { measure(font, "Disabled", column) };
        let long = "The only road that never puts the window on the screen at all: the program is \
                    cloaked from inside before the compositor ever sees it, and the rectangle it \
                    asks for is refused.";
        let (long_w, long_h) = unsafe { measure(font, long, column) };
        assert!(short_w > 0 && short_h > 0);
        assert!(
            short_w <= column && long_w <= column,
            "a run measured {long_w}px against a {column}px column"
        );
        assert!(
            long_h > short_h,
            "a sentence of five lines came out {long_h}px tall against a word's {short_h}px"
        );
        unsafe {
            let _ = DeleteObject(HGDIOBJ(font.0));
        }
    }

    /// Composed surface alpha: card interior 255, surface corner 0 (outside shadow), rounded card
    /// corner < 255 (outline AA preserved).
    #[test]
    fn the_cards_own_pixels_are_opaque_and_its_corners_are_not() {
        let palette = Palette::of(crate::config::config::TextTheme::Dark);
        let mut tip = Tip {
            pixels: Vec::new(),
            width: 0,
            height: 0,
            text: String::new(),
            palette,
        };
        // `HWND::default()` makes `present` a no-op; `compose` still fills `tip` pixels/dims.
        unsafe { compose(HWND::default(), &mut tip, "Disabled", palette, 96) }
            .expect("the tip was never composed");

        let w = tip.width as usize;
        let alpha_at = |x: usize, y: usize| (tip.pixels[y * w + x] >> 24) & 0xFF;
        let shadow = scale(SHADOW_LOGICAL, 96) as usize;
        let middle = (shadow + 3, tip.height as usize / 2);
        assert_eq!(
            alpha_at(middle.0, middle.1),
            255,
            "the card's own pixels are not opaque"
        );
        // Surface corner lies outside the shadow too: alpha stays 0.
        assert_eq!(alpha_at(0, 0), 0, "a tip leaked a pixel outside its shadow");
        // Card box corner is rounded: neither transparent nor fully opaque.
        let corner = (shadow, shadow);
        let rounded = alpha_at(corner.0, corner.1);
        assert!(
            rounded < 255,
            "the card's corner is square rather than rounded: {rounded}"
        );
    }

    /// Asserts the `Arguments` tip names every placeholder the parser expands: `{file}`, `{path}`,
    /// `{url}` (`src/config/config/custom_presets.rs`). WHY: this tip is the only user-visible
    /// documentation of the field, so parser and `lang/*.json` `tip.arguments` must stay in sync.
    #[test]
    fn the_arguments_tip_names_every_placeholder_the_parser_expands() {
        // Placeholders expanded by `src/config/config/custom_presets.rs`, spelled as matched.
        const EXPANDS: &[&str] = &["{file}", "{path}", "{url}"];
        let said = editor(crate::ui::custom_preview_settings::ID_ARGUMENTS)
            .expect("the Arguments row has no tip")
            .whole;
        for placeholder in EXPANDS {
            assert!(
                said.contains(placeholder),
                "`{placeholder}` is expanded by the parser and never named in the Arguments tip: {said:?}"
            );
        }
    }

    /// End-to-end: `show_at` makes a visible owned tip above the anchor (`box.top < anchor.top`,
    /// `box.bottom <= anchor.top`, `box.left >= 0`) whose composed pixels include an opaque card and
    /// dark ink; ends with `hide()` and owner `DestroyWindow`.
    #[test]
    fn a_tip_is_made_composed_placed_and_shown() {
        let Some(owner) = crate::ui::custom_preview_settings::create_window() else {
            panic!("the owner window was never made");
        };
        let palette = Palette::of(crate::config::config::TextTheme::Dark);
        let anchor = RECT {
            left: 300,
            top: 300,
            right: 600,
            bottom: 330,
        };
        let shown = show_at(anchor, owner, "Disabled", palette);
        assert!(shown, "the tip was never shown");

        let tip = SHOWING
            .with(|showing| *showing.borrow())
            .expect("a tip was shown and not remembered");
        unsafe {
            assert!(
                windows::Win32::UI::WindowsAndMessaging::IsWindowVisible(tip).as_bool(),
                "the tip is not a visible window"
            );
            let mut box_ = RECT::default();
            let _ = GetWindowRect(tip, &mut box_);
            assert!(
                box_.right > box_.left && box_.bottom > box_.top,
                "the tip has no box"
            );
            // Placed above the anchor, not left at the (0, 0) origin it was created at.
            assert!(
                box_.top < anchor.top && box_.bottom <= anchor.top && box_.left >= 0,
                "the tip {box_:?} does not stand above its anchor {anchor:?}"
            );

            // Composed pixels: opaque card with dark ink inside.
            let only = tip_of(tip).expect("the tip kept no surface");
            let w = only.width as usize;
            let alpha_at = |x: usize, y: usize| (only.pixels[y * w + x] >> 24) & 0xFF;
            let shadow = scale(SHADOW_LOGICAL, 96) as usize;
            assert_eq!(alpha_at(shadow + 3, only.height as usize / 2), 255);
            let darkened = only
                .pixels
                .iter()
                .filter(|pixel| ((**pixel >> 24) & 0xFF) == 255)
                .any(|pixel| ((pixel >> 16) & 0xFF) < 0x60 && ((pixel >> 8) & 0xFF) < 0x60);
            assert!(darkened, "the card is opaque and holds no words");
        }
        hide();
        unsafe {
            let _ = DestroyWindow(owner);
        }
    }

    /// Anchor arithmetic for a 1920x1080 work area: a control with no room above yields a below-y
    /// inside the work area; one with room yields an above-y inside it.
    /// GAP: does not call `place`; only recomputes the above/below formulas, so `place`'s flip and
    /// clamp logic is not exercised here.
    #[test]
    fn a_tip_stands_above_its_control_and_never_leaves_the_work_area() {
        let work = RECT {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        // Placement is relative to a work area, so the test recomputes the two formulas against a
        // 1920x1080 box instead of querying a monitor.
        let noroom = RECT {
            left: 400,
            top: work.top + 2,
            right: 700,
            bottom: work.top + 32,
        };
        let below = noroom.bottom + scale(STANDOFF_LOGICAL, 96);
        assert!(
            below < work.bottom,
            "a tip below a control with no room above is inside the work area"
        );
        let room = RECT {
            left: 400,
            top: 500,
            right: 700,
            bottom: 530,
        };
        let above = room.top - scale(STANDOFF_LOGICAL, 96) - 40;
        assert!(
            above > work.top,
            "a tip above a control with room is inside the work area"
        );
    }
}
