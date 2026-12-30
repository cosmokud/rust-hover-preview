//! Explorer-window state: window counts (`total`/`visible`/`reachable`), the foreground cover
//! rect, the `ExplorerState` derivation and pace ladder, and the pure press-routing predicates
//! the hook and the wheel callback use (`src/shell/wheel_input.rs::note_a_press_on`).
//!
//! XREF: `src/shell/explorer_hook/views.rs::ExplorerWindowCounts`,
//! `src/shell/window_classes.rs` (class predicates), `src/app/seam.rs` (published facts),
//! `src/ui/preview_window/pin_lifecycle.rs` (lowering/band), `src/shell/explorer_hook/main_loop.rs`
//! (state reader/pacing).

use super::*;
use crate::shell::window_classes;

/// Whether the foreground window is a listing this hook answers for: `is_explorer_window`
/// (`src/shell/explorer_hook/focus_items.rs`: `src/app/seam.rs::a_listing_is_previewed` memoized
/// per HWND for `EXPLORER_WINDOW_CACHE_TTL_MS` = 1 s) — Explorer folder frame, gated browse dialog /
/// Everything / Q-Dir / Arke / rustyfiles / GPUI app, visible desktop icon view; invalid foreground
/// answers false.
///
/// XREF: `src/shell/explorer_hook/main_loop.rs` (reading passed to `PinFront::read`, keyboard-focus
/// probe, cold-pin press fallback), `src/shell/explorer_hook/probe_trace.rs`,
/// `src/app/seam.rs::note_a_pin_press` (test helper). `cold_pin_choice` reads the focused listing
/// item only when `explorer_fg`; otherwise the pointer is read. Uncached sibling:
/// `the_front_is_a_listing`.
pub(crate) fn is_foreground_explorer() -> bool {
    unsafe {
        let foreground = GetForegroundWindow();
        if foreground.is_invalid() {
            return false;
        }
        is_explorer_window(foreground)
    }
}

/// Whether the foreground window is a listing this hook answers for: `GetForegroundWindow` plus
/// uncached `src/app/seam.rs::a_listing_is_previewed` (Explorer folder frame; gated browse dialog /
/// Everything / Q-Dir / Arke / rustyfiles / GPUI app; visible desktop icon view). No lock, no heap
/// allocation; class checks plus the GPUI process-image check.
///
/// UNCACHED, unlike `is_foreground_explorer` (1 s HWND memo `is_explorer_window`): a dialog appears
/// and goes with one keystroke and HWNDs are reused, so a memo entry could answer for the window it
/// replaced.
///
/// XREF: `src/ui/preview_window/pin_lifecycle.rs` — `the_pin_may_stand_over_the_front`,
/// `settle_the_following_band`, `settle_the_pin_after_the_setting_moved`, `show_pinned_window`
/// (`the_front_is_the_pin_or_a_listing`): a pin is owed the front over any listing kind, so a pick
/// in a program's Open dialog leaves the pin in front of that dialog as a pick in a folder view
/// leaves it in front of the folder (`src/shell/explorer_hook/file_dialog.rs`).
pub(crate) fn the_front_is_a_listing() -> bool {
    unsafe {
        let foreground = GetForegroundWindow();
        !foreground.is_invalid() && crate::app::seam::a_listing_is_previewed(foreground)
    }
}

/// Whether the WebView2 engine host window or one of its browser child windows owns the keyboard:
/// `webview_preview::showing_hwnd()` (seam fact `src/app/seam.rs::ENGINE_HWND`) or an `IsChild` of
/// it equals `GetForegroundWindow`.
///
/// Only a running HTML page can activate (`webview_preview::page_runs`: HTML while `render_html`
/// is on); SVG documents and font specimens carry `WS_EX_NOACTIVATE` and answer `MA_NOACTIVATE`
/// (`src/engines/webview_preview/environment.rs::{ex_style_for, mouse_activate_answers}`), so a
/// foreground hit on this family is a page the user clicked into. Foreground, not pointer: the
/// hand can rest elsewhere while the page keeps the keyboard.
///
/// Caller: `src/shell/explorer_hook/input.rs::navigation_input` returns `NavigationInput::default()`
/// after its `GetAsyncKeyState` pass (bits must be spent) so the folder view sees none of the
/// page's keys. Child check mirrors `cursor_preview_hover`'s engine arm
/// (`src/ui/preview_window/hover_facts.rs`).
///
/// Published fact, not a local handle (one atomic, no lock): with previews in a separate viewer
/// process the host lives there, so the tray's copy would read `0`.
pub(super) fn engine_owns_the_keyboard() -> bool {
    let engine = webview_preview::showing_hwnd();
    if engine == 0 {
        return false;
    }

    unsafe {
        let engine = HWND(engine as *mut _);
        let foreground = GetForegroundWindow();
        if foreground.is_invalid() {
            return false;
        }

        (foreground.0 as isize) == engine.0 as isize || IsChild(engine, foreground).as_bool()
    }
}

/// Whether `hwnd` is in the maximized show state (`GetWindowPlacement` -> `showCmd ==
/// SW_SHOWMAXIMIZED`); false when the placement cannot be read.
pub(super) fn is_window_maximized(hwnd: HWND) -> bool {
    unsafe {
        let mut placement = WINDOWPLACEMENT {
            length: std::mem::size_of::<WINDOWPLACEMENT>() as u32,
            ..Default::default()
        };
        if GetWindowPlacement(hwnd, &mut placement).is_ok() {
            return placement.showCmd == SW_SHOWMAXIMIZED.0 as u32;
        }
    }
    false
}

/// Whether `hwnd` covers the display it is on: `GetWindowRect` reaches every side of the
/// `MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST)` monitor rect within
/// `FULLSCREEN_TOLERANCE_PX`. False when the window rect, monitor or `GetMonitorInfoW` fails.
///
/// WHY the window's own monitor rather than `SM_CXSCREEN` (primary display): on a 4K display
/// beside a 1080p primary every window bigger than 1920x1080 read as fullscreen though most of its
/// display was showing, and a game covering the 1080p display beside a 4K one was missed. Both
/// errors invert the covered-window answer: Explorer read as hidden behind a window that does not
/// reach it, or as reachable behind one that covers the display it sits on.
pub(super) fn is_window_fullscreen(hwnd: HWND) -> bool {
    // UNIT: px; a window edge may fall short of its monitor edge by up to this much (or overhang
    // it) and still count as covering the display — a border or shadow drawn outside leaves a
    // 1-2 px gap.
    const FULLSCREEN_TOLERANCE_PX: i32 = 2;

    unsafe {
        let mut window_rect = RECT::default();
        if GetWindowRect(hwnd, &mut window_rect).is_err() {
            return false;
        }

        let monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        if monitor.is_invalid() {
            return false;
        }

        let mut info = MONITORINFO {
            cbSize: std::mem::size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if !GetMonitorInfoW(monitor, &mut info).as_bool() {
            return false;
        }

        let display = info.rcMonitor;
        window_rect.left <= display.left + FULLSCREEN_TOLERANCE_PX
            && window_rect.top <= display.top + FULLSCREEN_TOLERANCE_PX
            && window_rect.right >= display.right - FULLSCREEN_TOLERANCE_PX
            && window_rect.bottom >= display.bottom - FULLSCREEN_TOLERANCE_PX
    }
}

/// The rect in which the foreground window hides what is behind it, or `None` when it hides
/// nothing: invalid foreground, any listing (`is_explorer_window`, i.e. cached
/// `a_listing_is_previewed`), a desktop class (`a_foreground_of_this_class_covers_what_is_behind`),
/// a window neither maximized nor fullscreen, or `GetWindowRect` failing.
///
/// INVARIANT: a listing never covers anything, whatever its box — the listing check runs before
/// the rectangle, so a maximized dialog cannot reach `window_is_behind_cover` and put the loop to
/// sleep out of the listing its own items are read in.
///
/// WHY the rect, not "foreground is maximized": on an extended desktop a maximized window hides
/// only its own display; treating it as hiding every Explorer window sent the state to
/// `HiddenByForeground` (no pointer polling) while an Explorer window on the second display was
/// reachable — a pointer crossing there showed nothing until Explorer was clicked.
///
/// `foreground` is handed in because `get_explorer_state` reads `GetForegroundWindow` once and
/// asks it both the listing question and this one (two reads can name two windows if an
/// activation lands between them).
pub(super) fn foreground_cover_rect(foreground: HWND) -> Option<RECT> {
    unsafe {
        if foreground.is_invalid() || is_explorer_window(foreground) {
            return None;
        }

        // Desktop classes before the rectangle: a desktop window covers nothing whatever its box
        // says (see `a_foreground_of_this_class_covers_what_is_behind`).
        let mut name = [0u16; 32];
        let len = GetClassNameW(foreground, &mut name).max(0) as usize;
        let class = String::from_utf16_lossy(&name[..len.min(name.len())]);
        if !a_foreground_of_this_class_covers_what_is_behind(&class) {
            return None;
        }

        // Only a maximized or fullscreen window covers anything whole.
        if !(is_window_maximized(foreground) || is_window_fullscreen(foreground)) {
            return None;
        }

        let mut rect = RECT::default();
        GetWindowRect(foreground, &mut rect).ok()?;
        Some(rect)
    }
}

/// Whether a foreground window of `class` may hide a listing behind it at all: false for the
/// desktop classes `Progman`/`WorkerW` (ASCII case-insensitive), true otherwise.
///
/// GOTCHA: the desktop is drawn over the display to the pixel and reads as a fullscreen window
/// hiding every Explorer window on it — `HiddenByForeground` sleeps the loop until another window
/// is clicked. A foreground left on the desktop (a killed player of this app's, a press on the
/// wallpaper) is not a window over the listing. `Progman`/`WorkerW` are also never
/// `src/shell/window_classes.rs::explorer_class_matches`; the desktop counts as a listing only via
/// `desktop_listing_matches` (visible icon view). Asked of a class rather than of a window so it
/// needs no desktop underneath (`foreground_cover_rect` reads the class name first).
pub(super) fn a_foreground_of_this_class_covers_what_is_behind(class: &str) -> bool {
    !(class.eq_ignore_ascii_case("Progman") || class.eq_ignore_ascii_case("WorkerW"))
}

/// Whether `hwnd` is hidden behind the foreground cover: its whole rect lies inside `cover`
/// (`rect_contains`).
///
/// CONTRACT: `cover == None` answers false; an unreadable `hwnd` rect answers false too. WHY:
/// hidden feeds `HiddenByForeground`, the state that stops polling the pointer, so where the two
/// cannot be told apart the answer that keeps previews alive wins.
pub(super) fn window_is_behind_cover(hwnd: HWND, cover: Option<RECT>) -> bool {
    let Some(cover) = cover else {
        return false;
    };

    let mut rect = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut rect) }.is_err() {
        return false;
    }

    rect_contains(cover, rect)
}

/// Whether `outer` holds `inner` whole, shared edges included (`inner.left >= outer.left`,
/// `inner.right <= outer.right`, same for `top`/`bottom`).
pub(super) fn rect_contains(outer: RECT, inner: RECT) -> bool {
    inner.left >= outer.left
        && inner.top >= outer.top
        && inner.right <= outer.right
        && inner.bottom <= outer.bottom
}

/// Whether `hwnd` is minimized (`IsIconic`).
pub(super) fn is_window_minimized(hwnd: HWND) -> bool {
    unsafe { IsIconic(hwnd).as_bool() }
}

/// `EnumWindows` callback: fold `hwnd` into the `ExplorerWindowCounts` behind `lparam` and return
/// `BOOL(1)` to continue enumerating.
///
/// Counts `src/shell/window_classes.rs::explorer_class_matches` (Explorer folder frames) and
/// `desktop_listing_matches` (the visible desktop icon view): a match increments `total`; visible
/// and not minimized increments `visible`; not `window_is_behind_cover(hwnd, counts.cover)`
/// increments `reachable`.
///
/// SAFETY: `lparam` must be the pointer handed by `get_explorer_window_counts`
/// (`&mut ExplorerWindowCounts as *mut _ as isize`), alive and exclusively borrowed for the
/// synchronous `EnumWindows` call; the callback dereferences it as `&mut` and touches nothing else.
pub(super) unsafe extern "system" fn enum_explorer_windows_callback(
    hwnd: HWND,
    lparam: LPARAM,
) -> BOOL {
    let counts = &mut *(lparam.0 as *mut ExplorerWindowCounts);

    // Count Explorer folder frames and the desktop icon view; the desktop counts beside folder
    // windows so a desktop-only run keeps polling the pointer (see
    // `src/shell/explorer_hook/desktop.rs` and `src/shell/window_classes.rs::desktop_listing_matches`).
    if window_classes::explorer_class_matches(hwnd) || window_classes::desktop_listing_matches(hwnd)
    {
        counts.total += 1;
        if IsWindowVisible(hwnd).as_bool() && !is_window_minimized(hwnd) {
            counts.visible += 1;
            if !window_is_behind_cover(hwnd, counts.cover) {
                counts.reachable += 1;
            }
        }
    }

    BOOL(1)
}

/// Walk top-level windows with `EnumWindows` and return `ExplorerWindowCounts` for `cover`:
/// `total` = Explorer folder frames + desktop icon view, `visible` = showing and not minimized,
/// `reachable` = visible and not behind `cover` (see `enum_explorer_windows_callback`).
///
/// WHY `EnumWindows` on top-level HWNDs rather than `ShellWindows` COM: COM makes Explorer's shell
/// automation providers allocate during idle polling.
///
/// The `EnumWindows` result is ignored: on failure the counts gathered so far are returned.
pub(super) fn get_explorer_window_counts(cover: Option<RECT>) -> ExplorerWindowCounts {
    let mut counts = ExplorerWindowCounts {
        total: 0,
        visible: 0,
        reachable: 0,
        cover,
    };

    // SAFETY: `counts` is a live local for the synchronous `EnumWindows` call; `lparam` points at
    // it and the callback (`enum_explorer_windows_callback`) casts it back to
    // `&mut ExplorerWindowCounts`.
    unsafe {
        let _ = EnumWindows(
            Some(enum_explorer_windows_callback),
            LPARAM(&mut counts as *mut ExplorerWindowCounts as isize),
        );
    }

    counts
}

/// Explorer window arrangement for the loop's pacing (`explorer_pace`); derived by
/// `explorer_state_from_counts` (foreground listing / own-window rows short-circuit the counts).
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum ExplorerState {
    /// `counts.total == 0`: no Explorer folder frame and no visible desktop icon view; deepest
    /// sleep.
    NoExplorerWindows,
    /// `total > 0`, `visible == 0`: every counted window minimized; long sleep.
    AllMinimized,
    /// `visible > 0`, `reachable == 0`: every showing window lies inside the foreground cover rect
    /// on its display; the pointer cannot reach one; long sleep.
    HiddenByForeground,
    /// Reachable Explorer window(s) exist, nothing of ours or a listing in front; medium sleep.
    VisibleNotFocused,
    /// Foreground listing, a pin up over reachable Explorer windows, or a window of ours with a pin
    /// up; ticks at `tick_ms`.
    ActiveFocus,
}

/// Current `ExplorerState` for the loop's pacing; reads `GetForegroundWindow` once.
///
/// ORDER: `explorer_class_matches(foreground)` (Explorer folder frame) -> `ActiveFocus` with no
/// window walk; else `is_explorer_window(foreground)` (any listing) -> `foreground_is_a_listing`;
/// else `is_our_own_window(foreground) || the_pin_of_the_window(foreground)` ->
/// `foreground_is_ours`; then `get_explorer_window_counts(foreground_cover_rect(foreground))` and
/// `explorer_state_from_counts`.
pub(super) fn get_explorer_state() -> ExplorerState {
    // Foreground read once for both questions: whether it is a listing (asked before the walk)
    // and the region it hides what is behind, where it hides anything.
    let foreground = unsafe { GetForegroundWindow() };

    // Explorer folder frame in front is the active arrangement: return before the walk. Only
    // folder frames take this path — dialogs and other listings go below through `is_explorer_window`.
    if !foreground.is_invalid() && crate::shell::window_classes::explorer_class_matches(foreground)
    {
        return ExplorerState::ActiveFocus;
    }

    // Other listings (browse dialog, Everything, Q-Dir, Arke, rustyfiles, GPUI app) are not counted
    // by the walk — counting them would move Explorer's pace and covered-window rule — so the
    // listing fact is passed to `explorer_state_from_counts`, which answers `ActiveFocus` and keeps
    // the pointer polled where `NoExplorerWindows` would sleep while the user picks a file in
    // Chrome's `Ctrl`+`O` or hovers a row in Everything.
    let foreground_is_a_listing = !foreground.is_invalid() && is_explorer_window(foreground);

    // A window of ours in front (viewer-process window, bubble/menu, engine page, or the published
    // pin/pin-video handle) is not a program over the listing: the pointer can still be over a
    // listing behind it — including kinds the walk does not count (Arke, rustyfiles, Everything,
    // Q-Dir) — so `explorer_state_from_counts` gives the pointer row (with no pin, that is
    // `VisibleNotFocused`) rather than letting `NoExplorerWindows`/`AllMinimized` sleep the pointer.
    let foreground_is_ours = !foreground.is_invalid()
        && (is_our_own_window(foreground)
            || crate::app::seam::the_pin_of_the_window(foreground.0 as u64).is_some());

    // The walk over Explorer's windows, each checked against the foreground cover rect.
    let counts = get_explorer_window_counts(foreground_cover_rect(foreground));
    explorer_state_from_counts(
        &counts,
        crate::app::seam::the_pin_is_up(),
        foreground_is_a_listing,
        foreground_is_ours,
    )
}

/// Whether `window` is one of this app's own rather than Explorer's: any window of a viewer
/// process (`preview_window_is_at`), the pin's or bubble's own menu windows
/// (`press_is_on_the_pins_own_menu`), or the WebView2 engine host window / one of its browser
/// children (`ENGINE_HWND` + `IsChild`).
///
/// CONTRACT: a press on one of our windows standing over a listing is read as a press on the
/// listing underneath (`click_is_over_a_listing`, where `PinUpdateWatch::follow` passes this as
/// `over_our_own`), while `press_is_answered` excludes it so the pin is not lowered for it. Where
/// the shell names this window instead of the row, the click is also read from the focused item
/// (`PinUpdateWatch::click_picked_item`).
pub(super) fn is_our_own_window(window: HWND) -> bool {
    if preview_window_is_at(window) || press_is_on_the_pins_own_menu(window) {
        return true;
    }

    // The host window is a viewer-process window (`preview_window_is_at`); the page inside is
    // drawn in browser-process windows, which `IsChild` covers. Handle from
    // `src/app/seam.rs::ENGINE_HWND` (`webview_preview::showing_hwnd`).
    // GOTCHA: `src/ui/preview_window/pin_drag.rs::engine_window_is_at` also checks
    // `webview_preview::browser_pid()` for browser windows outside the host tree.
    let engine = webview_preview::showing_hwnd();
    engine != 0
        && unsafe {
            let engine = HWND(engine as *mut _);
            window == engine || IsChild(engine, window).as_bool()
        }
}

/// Whether `window` belongs to a viewer process (`src/app/seam.rs::window_is_a_viewers`): the
/// preview/pin window and every window the preview side creates (film host, captions, bubble, menu,
/// taskbar stand-in, engine host).
///
/// CONTRACT: process id only — `THE_VIEWER`, or `0` resolved to the current pid (in-process run),
/// or a detached viewer pid in `DETACHED_VIEWER_PIDS`; invalid window answers false. WHY process:
/// the preview side creates windows on demand, so a published window list would leak and need a
/// second seam fact.
pub(super) fn preview_window_is_at(window: HWND) -> bool {
    !window.is_invalid() && crate::app::seam::window_is_a_viewers(window.0 as isize)
}

/// Whether a press puts the standing window of ours behind the window it landed in: the whole of
/// what `Always On Top` off means on the press road.
///
/// CONTRACT: `pressed && ours_stands && !always_on_top && !ours && !the_listing_answers`.
/// `ours` = `press_is_inside_ours(window, point)`; `ours_stands` = `a_window_of_ours_stands`;
/// `always_on_top` = `our_window_stands_over_everything`; `the_listing_answers` =
/// `the_pick_road_answers`. Pure so tests drive it without a window of ours
/// (`src/shell/explorer_hook/tests/presses.rs`; same pattern as `press_is_outside_the_pin_window`).
///
/// WHY the press and not a foreground transition: a press inside the already-active window (the
/// listing's tree, rows, gap, toolbar) moves no foreground — only child focus — so a demotion
/// wired to foreground change never fired (`src/ui/preview_window/pin_lifecycle.rs::lower_pinned_preview`).
/// The press names the window the user is working in: Explorer, a child of it, another program, or
/// the desktop (the preview loop treats a desktop frame as no place to lower a pin behind).
///
/// GOTCHA: `the_listing_answers` keeps a pick from flashing the listing over the pin. With
/// `PIN_FOLLOWS_THE_LISTING` a press in the listing behind a following pin is a pick whose raise
/// is the answer; lowering first answers it twice and shows Explorer over the pin until the raise
/// lands (the mouse-pick flash; a key pick presses nothing). A press naming no file is still
/// answered behind by `pin_press_was_not_a_pick`.
pub(crate) fn a_press_puts_us_behind(
    pressed: bool,
    ours: bool,
    ours_stands: bool,
    always_on_top: bool,
    the_listing_answers: bool,
) -> bool {
    pressed && ours_stands && !always_on_top && !ours && !the_listing_answers
}

/// Whether a press on `window` is one the pick road will answer, so the pin must not be lowered
/// behind it: `the_pin_follows_the_listing()` (`PIN_FOLLOWS_THE_LISTING`) and either
/// `src/shell/window_classes.rs::popup_class_matches(window)` or
/// `src/app/seam.rs::a_listing_is_previewed(window)`.
///
/// Both halves matter: the switch makes a listing pick the pin's business (off: a press in the
/// listing lowers the pin as before); `a_listing_is_previewed` covers every listing kind (folder
/// frame, gated browse dialog / Everything / Q-Dir / Arke / rustyfiles / GPUI app, visible desktop
/// icon view), so a pick in a program's Open dialog answers like one in a folder window
/// (`src/shell/explorer_hook/file_dialog.rs`).
///
/// GOTCHA: a popup (`tooltips_class32` tooltip, `#32768` menu) over a row answers as the row does —
/// it is drawn over the rows and takes no press, so read as another program's window the pin is
/// lowered behind it and raised again by the pick (one-click flash). Asked before the listing
/// predicate because a popup is its own root (frame/class tests say no for it).
///
/// Class checks plus the GPUI process-image check; no lock, no heap allocation: runs inside a
/// `WH_MOUSE_LL` callback (`src/shell/wheel_input.rs::note_a_press_on`).
pub(crate) fn the_pick_road_answers(window: HWND) -> bool {
    if !crate::app::seam::the_pin_follows_the_listing() {
        return false;
    }

    // A popup over a listing is no place for the pin to go behind, whatever it belongs to:
    // `tooltips_class32` and `#32768` are drawn over the rows, take no press, and the hit test can
    // name them for a press on the row beneath. `the_window_under_the_point` strips tooltips, but
    // `#32768` menus (and any popup handed here directly) still arrive. Asked before the listing
    // predicate because a popup is its own root: the frame/class tests answer no for it.
    if crate::shell::window_classes::popup_class_matches(window) {
        return true;
    }

    crate::app::seam::a_listing_is_previewed(window)
}

/// Whether the point a press landed on is inside any window of ours: the broad answer the press
/// road asks (`src/shell/wheel_input.rs::note_a_press_on`, `a_press_lands_on_ours`).
///
/// `is_our_own_window` alone is not enough: it answers viewer-process windows and the browser page
/// inside `ENGINE_HWND`, but the film's player window (mpv/ffplay, another process, published as
/// `PIN_KEYS_VIDEO`) is answered by `the_pin_of_the_window(window)`. The hit test is not enough
/// either: a film host answers `HTTRANSPARENT`, so `WindowFromPoint` over the pin's picture names
/// the listing behind it — the point is also checked against `preview_window_rect()`
/// (`PIN_WINDOW_BOX`, half-open `[left, right) x [top, bottom)`), the same box `press_is_on_the_pin`
/// asks.
pub(crate) fn press_is_inside_ours(window: HWND, point: POINT) -> bool {
    is_our_own_window(window)
        || (!window.is_invalid()
            && crate::app::seam::the_pin_of_the_window(window.0 as u64).is_some())
        || crate::app::seam::preview_window_rect().is_some_and(|(left, top, right, bottom)| {
            point.x >= left && point.x < right && point.y >= top && point.y < bottom
        })
}

/// Whether a press counts as on a window of ours for the `Out of Focus → Close` counter, from the
/// three facts the press road reads: a window of ours by process or pin handle (`is_our_window`), a
/// point inside the pin's box (`in_pin_box`), and whether the pin really stands over the window the
/// hit test named there (`pin_stands_over_the_window`, from `a_pin_window_stands_over`).
///
/// CONTRACT: `is_our_window || (in_pin_box && pin_stands_over_the_window)`.
/// GOTCHA: unlike `press_is_inside_ours`, the box alone is not "ours" here — a pin another program
/// has been put in front of is behind that program and a press there is the other program's (a pin
/// that never held the focus is still closed by it).
pub(crate) fn press_is_ours_for_closing(
    is_our_window: bool,
    in_pin_box: bool,
    pin_stands_over_the_window: bool,
) -> bool {
    is_our_window || (in_pin_box && pin_stands_over_the_window)
}

/// Whether the standing pin's window is above `window` in the top-level z-order. Called only for a
/// press inside the pin's box that was not on one of our own windows (`press_counts_elsewhere`).
///
/// Walks upward from `the_frame_of(window)` with `GetWindow(GW_HWNDPREV)` looking for the published
/// `PIN_KEYS_OWNER` (the pin window; `PIN_KEYS_VIDEO` is not asked), capped at 512 steps.
fn a_pin_window_stands_over(window: HWND) -> bool {
    let owner = crate::app::seam::PIN_KEYS_OWNER.load(Ordering::Acquire) as isize;
    if owner == 0 || window.is_invalid() {
        return false;
    }

    let owner = HWND(owner as *mut _);
    let mut walk = crate::shell::window_classes::the_frame_of(window);
    let mut seen = 0usize;
    while !walk.is_invalid() && seen < 512 {
        if walk == owner {
            return true;
        }
        // SAFETY: `GetWindow` only reads the z-order of a handle the desktop gave out; dereferences
        // nothing.
        walk = unsafe { GetWindow(walk, GW_HWNDPREV) }.unwrap_or_default();
        seen += 1;
    }
    false
}

/// Whether a press at `point` landing on `window` is counted elsewhere by the `Out of Focus → Close`
/// counter: `!press_is_ours_for_closing(is_our_window, in_pin_box, pin_stands_over_the_window)`.
/// `is_our_window` = `is_our_own_window(window)` or `the_pin_of_the_window(window)`; `in_pin_box` =
/// `point` in `preview_window_rect()` (half-open); `pin_stands_over_the_window` =
/// `in_pin_box && !is_our_window && a_pin_window_stands_over(window)`. See `press_is_inside_ours`
/// for the lowering road's broader answer.
pub(crate) fn press_counts_elsewhere(window: HWND, point: POINT) -> bool {
    let is_our_window = is_our_own_window(window)
        || (!window.is_invalid()
            && crate::app::seam::the_pin_of_the_window(window.0 as u64).is_some());
    let in_pin_box =
        crate::app::seam::preview_window_rect().is_some_and(|(left, top, right, bottom)| {
            point.x >= left && point.x < right && point.y >= top && point.y < bottom
        });
    let pin_stands_over_the_window =
        in_pin_box && !is_our_window && a_pin_window_stands_over(window);
    !press_is_ours_for_closing(is_our_window, in_pin_box, pin_stands_over_the_window)
}

/// Whether a window of ours is standing to be put behind a press: `PIN_KEYS_OWNER != 0` — the
/// published standing pin window, or a detached window's own handle.
///
/// Asked of the published seam fact rather than `PIN_UP` because the press hook may take no lock,
/// and a detached window clears `PIN_UP` while still owing a press elsewhere its place
/// (`src/shell/wheel_input.rs::note_a_press` returns after this one atomic when false).
pub(crate) fn a_window_of_ours_stands() -> bool {
    crate::app::seam::PIN_KEYS_OWNER.load(Ordering::Acquire) != 0
}

/// Whether the standing window of ours is `Always On Top`: acquire load of
/// `src/app/seam.rs::PIN_KEYS_TOPMOST` (published each tick as `PIN_KEYS_OWNER != 0 &&
/// pin_always_on_top()`); a press must not lower it (`a_press_puts_us_behind`).
pub(crate) fn our_window_stands_over_everything() -> bool {
    crate::app::seam::PIN_KEYS_TOPMOST.load(Ordering::Acquire)
}

/// Whether a click at the pointer can be read out of a listing behind it: `over_explorer` (a listing
/// or inside/owned by one, `src/shell/explorer_hook/focus_items.rs::is_cursor_over_explorer_full`)
/// or `over_our_own` (one of our windows standing over a listing, `is_our_own_window`). Anything
/// else — another program, a browser, an empty desktop — has nothing behind it to read.
pub(super) fn click_is_over_a_listing(over_explorer: bool, over_our_own: bool) -> bool {
    over_explorer || over_our_own
}

/// Whether `window` is the collapsed pin's bubble window (`PIN_BUBBLE_HWND` via
/// `src/app/seam.rs::the_bubble_window`, matched by `window_is_the_slot`).
///
/// GOTCHA: the bubble window grows down to carry its own menu panel when a right-click opens it
/// (`src/ui/preview_window/pin_bubble.rs::open_bubble_menu`), so the window under a hand on a menu
/// row is the bubble; on the tick after a row was pressed it reads as the listing the panel covered
/// (`press_is_on_the_pins_own_menu`, `pin_menu_dismiss_ask`).
pub(super) fn bubble_window_is_at(window: HWND) -> bool {
    let bubble = crate::app::seam::the_bubble_window();
    window_is_the_slot(window, bubble)
}

/// Whether `window` is the handle held in `slot`, where `0` holds no window (`PIN_BUBBLE_HWND`,
/// `PIN_MENU_HWND` via `src/app/seam.rs::{the_bubble_window,the_menu_window}`); invalid windows
/// answer false.
pub(super) fn window_is_the_slot(window: HWND, slot: isize) -> bool {
    !window.is_invalid() && slot != 0 && window.0 as isize == slot
}

/// Whether a press read on a pinned tick is published to put the pin's menu away
/// (`src/ui/preview_window/requests.rs::request_pin_menu_dismiss` -> `PIN_MENU_DISMISS_REQUESTED`):
/// `pressed && !on_pin_window`.
///
/// GOTCHA: the pin window is `WS_EX_NOACTIVATE` and holds no capture except while its own menu is up
/// (then the card takes the pointer and answers the press itself,
/// `src/ui/preview_window/pin_menu.rs::pinned_menu_press`); a press on another window, the tray or
/// the bubble never reaches its window procedure, so the Explorer hook's poll is the only side that
/// sees it. `on_pin_window` is handed in by `pin_menu_dismiss_ask` so the rule is testable without a
/// window on screen.
pub(super) fn press_is_outside_the_pin_window(pressed: bool, on_pin_window: bool) -> bool {
    pressed && !on_pin_window
}

/// Whether a press read on this pinned tick publishes `request_pin_menu_dismiss`: `clicked` (the
/// mouse-hook click ticket) with the pointer window none of the pin's own — not
/// `preview_window_is_at`, not `bubble_window_is_at`, not `pin_menu_window_is_at`; the rule is
/// `press_is_outside_the_pin_window`.
///
/// Both halves come from one reading (`pointer`: on a click tick the click event's own point, not a
/// later reading — see `src/shell/explorer_hook/main_loop.rs`): the first press on a window is the
/// press that activates it, so the window that reading named is the one judged.
///
/// The bubble and pin-menu windows count as the pin's own: the collapsed pin leaves only the bubble
/// on screen, carries the same menu a card does, and a press on either (or on the menu clamped
/// under the cursor near a screen edge) is answered there
/// (`src/ui/preview_window/pin_bubble.rs::bubble_menu_press`), not by dismissing the menu.
pub(super) fn pin_menu_dismiss_ask(clicked: bool, tick_pointer: Option<&PointerTick>) -> bool {
    let on_the_pins_own_window = clicked
        && tick_pointer.is_some_and(|pointer| {
            preview_window_is_at(pointer.window)
                || bubble_window_is_at(pointer.window)
                || pin_menu_window_is_at(pointer.window)
        });

    press_is_outside_the_pin_window(clicked, on_the_pins_own_window)
}

/// Whether a press read on this tick is one a listing can answer for:
/// `click_is_over_a_listing(over_explorer, over_our_own) && !aimed_at_a_gone_window &&
/// !current_is_chrome && !previous_was_chrome`.
///
/// `aimed_at_a_gone_window` = the previous tick's pointer window destroyed (`window_is_gone`);
/// `current_is_chrome` / `previous_was_chrome` = `window_is_menu_popup_chrome` on the current and
/// previous tick's pointer window (computed only on a click tick in `PinUpdateWatch::follow`).
///
/// WHY the chrome refusals: `View ▸ Tiles` / `Sort ▸ Name` are popups over rows; the press picking
/// one dismisses it and the hand does not move, so the point falls back on the row it covered and
/// the lookup would answer a file the user never clicked. A destroyed popup is caught by
/// `aimed_at_a_gone_window`; a XAML popup that only hides is caught while up (`current_is_chrome`)
/// or on the poll after close (`previous_was_chrome`). Both ticks are asked because the press bit
/// is read on whichever tick finds it.
pub(super) fn press_is_a_listing(
    over_explorer: bool,
    over_our_own: bool,
    aimed_at_a_gone_window: bool,
    current_is_chrome: bool,
    previous_was_chrome: bool,
) -> bool {
    click_is_over_a_listing(over_explorer, over_our_own)
        && !aimed_at_a_gone_window
        && !current_is_chrome
        && !previous_was_chrome
}

/// Whether a press the hook read is on one of the pin's own buttons (`pin_button_covers`, published
/// half-open button boxes of the standing pin): the minimize such a press asks for must not arrive
/// with the file drawn under the button (`PinUpdateWatch::follow` excludes it from `pick`).
pub(super) fn press_is_the_pins_chrome(pressed: bool, on_a_pin_button: bool) -> bool {
    pressed && on_a_pin_button
}

/// Whether a press was read on the tick the pin window moved (`pin_moved` from
/// `PinUpdateWatch::note_pin_box(preview_window_rect())`, `the_pin_window_moved`): the box changed
/// under an unmoved hand, so the hit test names whatever the move uncovered.
///
/// Such a press is the pin's own gesture, neither a pick nor a no-pick: a resize, maximize or
/// double-clicked picture moves the window off the point the hand was on, the hit test names the
/// listing the pin moved across, and read as that listing's the press picks no file and lowers the
/// pin behind it (`pin_press_was_not_a_pick`). The move, not the new box, refuses it
/// (`press_is_on_the_pin`).
pub(super) fn press_is_the_pins_own_gesture(pressed: bool, pin_moved: bool) -> bool {
    pressed && pin_moved
}

/// Whether a press is one the pin itself took: `pressed` with `point` inside `pin_box`
/// (`point_in_box`, exclusive right/bottom).
///
/// The hit test cannot answer this: a film host answers `HTTRANSPARENT` so the press reaches the
/// pin's chrome, and the hit test over the pin's picture names the listing the pin was fitted over
/// (`src/ui/preview_window/pin_film_host.rs`). Read as that listing's, a press on the pin's own
/// picture picks no file (row gap) and `pin_press_was_not_a_pick` puts the pin back behind the
/// listing. `pin_box` is handed in because `PinUpdateWatch` already holds it from `note_pin_box`.
pub(super) fn press_is_on_the_pin(
    pressed: bool,
    point: POINT,
    pin_box: Option<(i32, i32, i32, i32)>,
) -> bool {
    pressed && pin_box.is_some_and(|pin_box| point_in_box(point, pin_box))
}

/// Whether a press is one the pin's own menu answered: the one-shot menu-press flag
/// (`menu_pressed`, set by `src/ui/preview_window/pin_menu.rs::note_pin_menu_pressed` and taken by
/// the hook), or `pressed` while `window` is the pin's or bubble's menu window
/// (`press_is_on_the_pins_own_menu`) or `previous_window` was on the previous tick.
pub(super) fn press_is_on_the_pins_menu(
    menu_pressed: bool,
    pressed: bool,
    window: HWND,
    previous_window: Option<HWND>,
) -> bool {
    menu_pressed
        || (pressed
            && (press_is_on_the_pins_own_menu(window)
                || previous_window.is_some_and(press_is_on_the_pins_own_menu)))
}

/// Whether a press is one the pin answers at all: `pressed && over_explorer && !over_our_own &&
/// !aimed_at_a_gone_window`.
///
/// The pin owes the listing an answer for every press in that listing's own window — frame, view,
/// toolbar, path bar, tabs, or a shell menu owned over its rows — because it is either a file
/// picked (`press_pinned_preview`) or a press that picked no file (`pin_press_was_not_a_pick`,
/// still lowering an ordinary pin). A press on one of our own windows is the pin being used
/// (`!over_our_own`); a press whose previous-tick window is gone names no place to go behind.
/// Separate from `press_is_a_listing` (the pick rule): a press on the path bar picks no file and is
/// still answered.
pub(super) fn press_is_answered(
    pressed: bool,
    over_explorer: bool,
    over_our_own: bool,
    aimed_at_a_gone_window: bool,
) -> bool {
    pressed && over_explorer && !over_our_own && !aimed_at_a_gone_window
}

/// Whether the hand's rest is a hover of the file under it: `on_hover && arrived && !spent &&
/// settled`. `on_hover` = `Update Preview → On Hover` and previews enabled; `arrived` = the hand
/// moved since the watch began; `spent` = this rest was already answered (`PinUpdateWatch::probed`);
/// `settled` = `hover_delay_ms` elapsed since the last move.
///
/// `probed` is set in `PinUpdateWatch::follow` by a pick, an answered hover over a listing, and a
/// press on this app's own menu panel (`press_is_on_the_pins_own_menu`): asked again, the menu
/// press would offer the file the row covered and bring a put-away pin back on it
/// (`bring_a_put_away_pin_back`). Cleared when the hand moves, the pin moves, or the pin swaps.
/// An Explorer popup is deliberately not spent: it is the listing being worked in.
pub(super) fn a_rest_is_a_hover(on_hover: bool, arrived: bool, spent: bool, settled: bool) -> bool {
    on_hover && arrived && !spent && settled
}

/// Whether `window` is a menu/flyout popup rather than something a listing can be read under:
/// one of this app's own menu panels (`press_is_on_the_pins_own_menu`) or a class matching
/// `class_is_menu_popup_chrome` (`window_class_of(window)`).
///
/// WHY: an owned Explorer popup reads as the listing to `is_cursor_over_explorer_full` (its
/// parent/owner chain reaches the frame), so without this a press on it reads as a listing press.
/// Two answers, either enough. Class name: XAML hosts
/// (`Microsoft.UI.Content.PopupWindowSiteBridge`, `Microsoft.UI.Content.DesktopChildSiteBridge`),
/// classic `#32768` menus, and the bare substrings `popup`/`flyout`/`menu` for older shells — none
/// in listing classes (`SysListView32` under `DirectUIHWND`, `CabinetWClass`/`ExplorerWClass`
/// frames, `RustHoverPreviewWindow`). Window handles: the two panels this app draws over a listing
/// — standing pin menu (`PIN_MENU_HWND`), collapsed pin bubble (`PIN_BUBBLE_HWND`) — matched by
/// handle so renaming those windows cannot turn a menu-row press into a press on the file behind.
///
/// Both the current and previous tick's pointer window are asked on a pinned click tick
/// (`PinUpdateWatch::follow`): the press bit is read while the popup is up or on the poll after it
/// closed. Read per call, not cached: at most two `GetClassNameW` calls on such a tick, none when
/// one of the app's own panels answered.
pub(super) fn window_is_menu_popup_chrome(window: HWND) -> bool {
    press_is_on_the_pins_own_menu(window) || class_is_menu_popup_chrome(&window_class_of(window))
}

/// Whether `window` is one of this app's own menu panels: the standing pin's menu window
/// (`pin_menu_window_is_at`) or the collapsed pin's bubble (`bubble_window_is_at`).
///
/// These two answer a press with a row instead of the listing underneath; a press on one spends the
/// hand's rest (`a_rest_is_a_hover`) so the file the row covered is not offered as a hover, and
/// they count as our windows for `is_our_own_window` and `window_is_menu_popup_chrome`. An Explorer
/// popup is deliberately not included: it is the listing being worked in.
pub(super) fn press_is_on_the_pins_own_menu(window: HWND) -> bool {
    pin_menu_window_is_at(window) || bubble_window_is_at(window)
}

/// Whether `window` is the standing pin's own menu window: the panel a pinned window draws in a
/// window of its own over the listing (`PIN_MENU_HWND` via `src/app/seam.rs::the_menu_window`,
/// created by `src/ui/preview_window/pin_menu_window.rs::pin_menu_window`).
///
/// A press on it is a menu row, not the file the row covers (`press_is_on_the_pins_own_menu`); the
/// card holds the pointer while the menu is up and answers the row itself
/// (`src/ui/preview_window/pin_menu.rs::pinned_menu_press`).
pub(super) fn pin_menu_window_is_at(window: HWND) -> bool {
    let menu = crate::app::seam::the_menu_window();
    window_is_the_slot(window, menu)
}

/// Whether `class` (any case) contains a popup-chrome substring: `#32768`, `sitebridge`, `popup`,
/// `flyout`, `menu`. Class-name half of `window_is_menu_popup_chrome`, written so the
/// classification is testable as strings (`src/shell/explorer_hook/tests/display.rs`).
pub(super) fn class_is_menu_popup_chrome(class: &str) -> bool {
    let class = class.to_ascii_lowercase();

    ["#32768", "sitebridge", "popup", "flyout", "menu"]
        .iter()
        .any(|chrome| class.contains(chrome))
}

/// Whether the window the previous tick named has been destroyed: `Some(valid hwnd)` with
/// `IsWindow(hwnd) == false`. `None` (first tick / no window read) and an invalid (null) handle
/// answer false — a tick that read no window is a gap, not a window that went away.
pub(super) fn window_is_gone(window: Option<HWND>) -> bool {
    window.is_some_and(|window| !window.is_invalid() && !unsafe { IsWindow(window) }.as_bool())
}

/// Derive the `ExplorerState` (loop sleep/recheck row) from the window counts and three facts read
/// once in `get_explorer_state`. Pure: `pin_up`, `foreground_is_a_listing` and `foreground_is_ours`
/// are handed in so tests drive it without windows (`src/shell/explorer_hook/tests/display.rs`).
///
/// ORDER (first match wins): `foreground_is_a_listing` -> `ActiveFocus` (a listing in front is the
/// pointer row; the counts say nothing about a dialog or a non-Explorer listing);
/// `foreground_is_ours` -> `ActiveFocus` when `pin_up`, else `VisibleNotFocused` (a pin's window is
/// the active arrangement; a detached window asks the pointer row even with no counted Explorer
/// window — the pointer may still be over Arke/rustyfiles/Everything/Q-Dir);
/// `counts.total == 0` -> `NoExplorerWindows`; `counts.visible == 0` -> `AllMinimized`;
/// `counts.reachable == 0` -> `HiddenByForeground`; `pin_up` -> `ActiveFocus`; else
/// `VisibleNotFocused`. A foreground that is neither a listing nor ours leaves the rows it had
/// (Explorer reachable beside it stays `VisibleNotFocused`; a modal dialog of another program's
/// covers nothing — `foreground_cover_rect`).
///
/// WHY the own-window row: read as any other program, a minimized/closed Explorer left the state at
/// `NoExplorerWindows`/`AllMinimized`, which sleeps without polling the pointer.
pub(super) fn explorer_state_from_counts(
    counts: &ExplorerWindowCounts,
    pin_up: bool,
    foreground_is_a_listing: bool,
    foreground_is_ours: bool,
) -> ExplorerState {
    if foreground_is_a_listing {
        return ExplorerState::ActiveFocus;
    }

    if foreground_is_ours {
        return if pin_up {
            ExplorerState::ActiveFocus
        } else {
            ExplorerState::VisibleNotFocused
        };
    }

    if counts.total == 0 {
        return ExplorerState::NoExplorerWindows;
    }

    if counts.visible == 0 {
        return ExplorerState::AllMinimized;
    }

    // No showing Explorer window is out from behind the foreground cover, on any display: the
    // pointer cannot reach one.
    if counts.reachable == 0 {
        return ExplorerState::HiddenByForeground;
    }

    // A pin up takes focus off Explorer on purpose (`pin_take_focus`) so the pin answers the
    // user's keys rather than the listing's; reading that as "Explorer visible but not focused"
    // dropped the loop to the medium cadence behind a preview on screen and in use. The minimized
    // and hidden rows above still win: there is no reachable listing to show the pin another file
    // from.
    if pin_up {
        return ExplorerState::ActiveFocus;
    }

    // Reachable Explorer window(s) exist, nothing of ours or a listing in front, no pin up.
    ExplorerState::VisibleNotFocused
}

/// `(sleep_ms, state_recheck_ms)` for `state`: the whole pace ladder. UNIT: ms.
///
/// `NoExplorerWindows` -> `DEEP_SLEEP_MS` (1000) / `STATE_RECHECK_DEEP_MS` (2000); `AllMinimized`
/// and `HiddenByForeground` -> `LONG_SLEEP_MS` (500) / `STATE_RECHECK_LONG_MS` (1000);
/// `VisibleNotFocused` -> `MEDIUM_SLEEP_MS` (150) / `STATE_RECHECK_MEDIUM_MS` (300); `ActiveFocus`
/// -> `tick_ms` / `STATE_RECHECK_ACTIVE_MS` (100). Constants: `src/shell/explorer_hook/view_sort.rs`.
///
/// XREF: `src/shell/explorer_hook/main_loop.rs` — hover tick sleep, state recheck in the hover,
/// held-back and pinned branches, and `held_back_sleep_ms`
/// (`explorer_pace(state, tick_ms).0.max(LONG_SLEEP_MS)`);
/// `src/shell/explorer_hook/tests/pin_without_previews.rs` asserts the ladder.
pub(super) fn explorer_pace(state: ExplorerState, tick_ms: u64) -> (u64, u64) {
    match state {
        ExplorerState::NoExplorerWindows => (DEEP_SLEEP_MS, STATE_RECHECK_DEEP_MS),
        ExplorerState::AllMinimized => (LONG_SLEEP_MS, STATE_RECHECK_LONG_MS),
        ExplorerState::HiddenByForeground => (LONG_SLEEP_MS, STATE_RECHECK_LONG_MS),
        ExplorerState::VisibleNotFocused => (MEDIUM_SLEEP_MS, STATE_RECHECK_MEDIUM_MS),
        ExplorerState::ActiveFocus => (tick_ms, STATE_RECHECK_ACTIVE_MS),
    }
}

/// State reading for the loop's pacing (`get_explorer_state`). The engines' away clock is separate
/// (`src/app/afk.rs`, `LAST_ACTIVITY_TICK_MS`), not this state.
pub(super) fn read_explorer_state() -> ExplorerState {
    get_explorer_state()
}
