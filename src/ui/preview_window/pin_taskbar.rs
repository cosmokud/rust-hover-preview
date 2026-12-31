//! Pin taskbar stand-in: the borderless top-level window (`RustHoverPreviewPinTaskbar`) that
//! supplies a taskbar button for a pin painted in the shared preview window, while previews stay
//! out of the taskbar and Alt+Tab (`WS_EX_TOOLWINDOW`).
//!
//! Own-window pins and film hosts wear their own taskbar button instead (`a_button_is_owed`
//! returns false; `pin_real_window::real_pin_style`, `pin_film_host`). This window exists so
//! `Pin Mode -> Minimize -> To Taskbar` never restyles the shared preview window: created on
//! demand and reused (`pin_taskbar_window`), kept 1x1 at `TASKBAR_OFFSCREEN`. Two forms: on-screen
//! pin -> un-minimized and DWM-mirrored (`show_pin_taskbar_mirroring`); put-away pin -> minimized
//! with the app's still bitmap forced (`show_pin_taskbar`). The Shell's taskbar restore reaches
//! this window and `pin_taskbar_proc` forwards it to the pin.
//!
//! GOTCHA: no frame/caption (`stand_in_style`): the Shell draws the taskbar hover from the window
//! itself, so any frame is drawn over the pin's own picture.

use super::*;

use windows::Win32::Foundation::BOOL;
use windows::Win32::Graphics::Dwm::{
    DwmSetWindowAttribute, DWMWA_FORCE_ICONIC_REPRESENTATION, DWMWA_HAS_ICONIC_BITMAP,
};
use windows::Win32::UI::WindowsAndMessaging::{
    DestroyWindow, IsIconic, IsWindow, SendMessageW, SetWindowTextW, ICON_BIG, ICON_SMALL,
    SC_CLOSE, SC_MINIMIZE, SC_RESTORE, SHOW_WINDOW_CMD, SW_MINIMIZE, SW_SHOWMINNOACTIVE,
    SW_SHOWNOACTIVATE, WA_ACTIVE, WINDOW_EX_STYLE, WINDOW_STYLE, WM_COMMAND,
    WM_DWMSENDICONICLIVEPREVIEWBITMAP, WM_DWMSENDICONICTHUMBNAIL, WM_QUERYOPEN, WM_SETICON,
    WS_EX_APPWINDOW, WS_MINIMIZEBOX, WS_POPUP, WS_SYSMENU,
};
/// Window class of the stand-in; registered with `pin_taskbar_proc` in
/// `src/ui/preview_window/event_loop.rs::run_preview_window`.
pub(super) const PIN_TASKBAR_CLASS: PCWSTR = w!("RustHoverPreviewPinTaskbar");

/// Stand-in HWND as `isize`, or `0` before creation / after `close_pin_taskbar`.
/// GOTCHA: nonzero does not mean visible or alive (`showing_taskbar_window`, `pin_taskbar_window`).
pub(super) static PIN_TASKBAR_HWND: AtomicIsize = AtomicIsize::new(0);

/// True only while `ask_the_stand_in` is inside `ShowWindow` for this app's own call.
///
/// GOTCHA: `WM_QUERYOPEN` arrives for the app's own `ShowWindow` on an iconic window just as for
/// the Shell's taskbar restore; `pin_taskbar_proc` answers `1` (allow open) while this is set and
/// otherwise calls `handle_taskbar_restore`.
static ASKING_THE_STAND_IN_UP: AtomicBool = AtomicBool::new(false);

/// Show `hwnd` in `form` and flag any `WM_QUERYOPEN` inside `ShowWindow` as this app's own.
///
/// WHY: an iconic window asked to show is first sent `WM_QUERYOPEN`; answering `0` leaves it
/// iconic, so mirroring would have no picture to take (see `show_pin_taskbar_mirroring`).
/// SAFETY: `hwnd` is this app's own stand-in window.
unsafe fn ask_the_stand_in(hwnd: HWND, form: SHOW_WINDOW_CMD) {
    ASKING_THE_STAND_IN_UP.store(true, Ordering::SeqCst);
    let _ = ShowWindow(hwnd, form);
    ASKING_THE_STAND_IN_UP.store(false, Ordering::SeqCst);
}

/// Off-screen stand-in coordinate for both `x` and `y`: far enough off every display that even a
/// momentary un-minimize cannot put a window on screen; only its taskbar button and mirrored
/// picture are meant to be seen (see `pin_taskbar_mirror`).
/// UNIT: virtual-screen desktop px (negative).
pub(super) const TASKBAR_OFFSCREEN: i32 = -32000;

/// Default window title before a file is named: the app's own name.
/// GOTCHA: same fallback literal is duplicated in `taskbar_title_for` and
/// `pin_real_window::REAL_PIN_TITLE`.
const TASKBAR_TITLE: PCWSTR = w!("Rust Preview");

/// Current taskbar-button title: UTF-16, NUL-terminated (`taskbar_title_for(pinned_path())`).
/// Recomputed from pin state on every call, never cached.
fn pin_taskbar_title() -> Vec<u16> {
    taskbar_title_for(pinned_path().as_deref())
}

/// UTF-16, NUL-terminated button title for `path`: its file name only (lossy), never the folder;
/// `None`, a path with no file name, or an empty name falls back to `Rust Preview`.
fn taskbar_title_for(path: Option<&Path>) -> Vec<u16> {
    let name = path
        .and_then(|path| path.file_name())
        .map(|name| name.to_string_lossy().into_owned())
        .filter(|name| !name.is_empty())
        .unwrap_or_else(|| "Rust Preview".to_string());

    name.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Write the current pin title (`pin_taskbar_title`) on `hwnd`; `SetWindowTextW` failure is ignored.
/// Used for the stand-in (`show_pin_taskbar*`), the film host (`pin_film_host.rs`) and the pin's
/// own window (`pin_lifecycle.rs`); no title is cached, so a file step is reflected on the next
/// call (see `refresh_pin_taskbar_title`).
/// SAFETY: `hwnd` is a window of this app's own.
pub(super) unsafe fn set_pin_taskbar_title(hwnd: HWND) {
    let title = pin_taskbar_title();
    let _ = SetWindowTextW(hwnd, PCWSTR(title.as_ptr()));
}

/// Re-write the title on the visible stand-in, if any: covers a file step or update that changes
/// the pinned file without tearing the stand-in down (`take_up_a_cold_pin`,
/// `event_loop.rs` collapsed-pin file step).
pub(super) fn refresh_pin_taskbar_title() {
    let Some(hwnd) = showing_taskbar_window() else {
        return;
    };

    // SAFETY: `hwnd` came from `showing_taskbar_window`, this app's own stand-in window.
    unsafe { set_pin_taskbar_title(hwnd) };
}

/// Show the stand-in in the form the pin asks for, or hide it when no button is owed.
///
/// CONTRACT: `!a_button_is_owed()` -> `hide_pin_taskbar()` and return (no pin, bubble-collapsed
/// or own-window pins owe no stand-in;
/// `src/ui/preview_window/event_loop.rs::apply_pin_topmost_change` is a road that
/// cannot tell which collapse a pin had). Else ensures the window (`pin_taskbar_window`), writes the
/// current title, then for a collapsed pin forces the app's own still
/// (`the_buttons_still_is_the_apps_own(hwnd, true)`) and asks `minimized_form(hwnd)` through
/// `ask_the_stand_in`; for an on-screen pin calls `show_pin_taskbar_mirroring()`.
/// ORDER: title and forced-still flag are written before `ShowWindow`.
/// SAFETY: Win32 window calls on this app's own stand-in.
pub(super) unsafe fn show_pin_taskbar() {
    if !a_button_is_owed() {
        hide_pin_taskbar();
        return;
    }

    let Some(hwnd) = pin_taskbar_window() else {
        return;
    };

    // WHY set on every show: the title is recomputed from pin state (`pin_taskbar_title`), so a
    // file step is picked up; assigned before the window is shown/minimized.
    set_pin_taskbar_title(hwnd);

    if pin_is_collapsed() {
        // Put-away form: minimize (not hide) so the Shell caches the last frame the window showed
        // for the hover (`pin_taskbar_mirror`), and force the app's own still because a window off
        // every display has no composition of its own (`the_buttons_still_is_the_apps_own`).
        the_buttons_still_is_the_apps_own(hwnd, true);
        ask_the_stand_in(hwnd, minimized_form(hwnd));
        return;
    }

    show_pin_taskbar_mirroring();
}

/// Tell DWM whether this window's taskbar stills come from the app's bitmap
/// (`DWMWA_FORCE_ICONIC_REPRESENTATION`), not from the window's own composition.
///
/// CONTRACT: `true` only while the pin is put away (stand-in minimized/off-screen or film host
/// minimized): the composition there is empty or stale (stand-in rows unpainted; film-host rows are
/// the black erase behind the DWM thumbnail), while the bitmap is the pin picture
/// (`pin_taskbar_mirror`). `false` for an on-screen pin: its hover is the live mirror, and forcing
/// the bitmap would freeze it.
/// Callers: stand-in (`show_pin_taskbar`, `show_pin_taskbar_mirroring`), film host and own pin
/// window (`pin_film_host::keep_the_pins_picture_for_the_taskbar`, `bring_the_film_back`,
/// `pin_bubble.rs::put_the_pins_window_in_the_taskbar`, `pin_lifecycle.rs::hide_pin_windows`,
/// `pin_bubble.rs::restore_pin`).
/// SAFETY: `hwnd` is a window of this app's; `DwmSetWindowAttribute` only writes the attribute.
pub(super) unsafe fn the_buttons_still_is_the_apps_own(hwnd: HWND, the_apps_own: bool) {
    #[cfg(test)]
    if the_apps_own {
        STILLS_FORCED.fetch_add(1, Ordering::SeqCst);
    } else {
        STILLS_GIVEN_BACK.fetch_add(1, Ordering::SeqCst);
    }
    let forced = BOOL(the_apps_own as i32);
    let _ = DwmSetWindowAttribute(
        hwnd,
        DWMWA_FORCE_ICONIC_REPRESENTATION,
        &forced as *const BOOL as *const core::ffi::c_void,
        std::mem::size_of::<BOOL>() as u32,
    );
}

/// Test-only count of `the_buttons_still_is_the_apps_own(hwnd, true)` calls (`STILLS_FORCED`).
///
/// GOTCHA: `DWMWA_FORCE_ICONIC_REPRESENTATION` is write-only (`DwmGetWindowAttribute` refuses it),
/// so tests observe this count, not the attribute state.
#[cfg(test)]
static STILLS_FORCED: AtomicU32 = AtomicU32::new(0);

/// Test-only read of `STILLS_FORCED`.
#[cfg(test)]
pub(super) fn stills_forced() -> u32 {
    STILLS_FORCED.load(Ordering::SeqCst)
}

/// Test-only count of `the_buttons_still_is_the_apps_own(hwnd, false)` calls (stills given back to
/// the window's own composition).
#[cfg(test)]
static STILLS_GIVEN_BACK: AtomicU32 = AtomicU32::new(0);

/// Test-only read of `STILLS_GIVEN_BACK`.
#[cfg(test)]
pub(super) fn stills_given_back() -> u32 {
    STILLS_GIVEN_BACK.load(Ordering::SeqCst)
}

/// Show the stand-in in its on-screen form: off-screen, un-minimized, via `SW_SHOWNOACTIVATE` so
/// the Shell composes it for a live hover mirror.
///
/// Writes the title, clears the forced still (`the_buttons_still_is_the_apps_own(hwnd, false)`),
/// then asks `SW_SHOWNOACTIVATE` through `ask_the_stand_in`. Sizing is left to the mirror
/// (`pin_taskbar_mirror::settle_mirror` -> `fit_mirror_window`).
/// SAFETY: Win32 calls on this app's own stand-in.
pub(super) unsafe fn show_pin_taskbar_mirroring() {
    let Some(hwnd) = pin_taskbar_window() else {
        return;
    };

    set_pin_taskbar_title(hwnd);
    // On-screen pin: mirrored live rather than supplied from the app bitmap
    // (`the_buttons_still_is_the_apps_own`).
    the_buttons_still_is_the_apps_own(hwnd, false);
    ask_the_stand_in(hwnd, SW_SHOWNOACTIVATE);
}

/// `SW_MINIMIZE` when the stand-in is visible (already up, e.g. mirroring an on-screen pin: the
/// Shell caches its last composed frame), else `SW_SHOWMINNOACTIVE` (never shown: asks the Shell
/// for a taskbar button and the minimized state in one call).
fn minimized_form(hwnd: HWND) -> SHOW_WINDOW_CMD {
    // SAFETY: `IsWindowVisible` only queries window state.
    if unsafe { IsWindowVisible(hwnd).as_bool() } {
        SW_MINIMIZE
    } else {
        SW_SHOWMINNOACTIVE
    }
}

/// Hide the stand-in when `PIN_TASKBAR_HWND` is nonzero, stopping the DWM mirror first; the HWND
/// stays in the slot for reuse (dead handles are recreated in `pin_taskbar_window`).
pub(super) unsafe fn hide_pin_taskbar() {
    let hwnd = PIN_TASKBAR_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return;
    }

    // Stop the mirror before hiding: a registration behind a hidden window would outlive the pin
    // (`pin_taskbar_mirror::stop_pin_mirror`).
    pin_taskbar_mirror::stop_pin_mirror();
    let _ = ShowWindow(HWND(hwnd as *mut _), SW_HIDE);
}

/// Destroy the stand-in for good: stop its mirror, forget `PIN_PICTURE` and the media toolbar
/// (`pin_taskbar_mirror::stop_pin_mirror`, `forget_the_pin_picture`,
/// `pin_taskbar_buttons::forget_media_toolbar`), clear `PIN_TASKBAR_HWND`, then `DestroyWindow`.
///
/// Callers: Shell Close (`pin_taskbar_proc` WM_CLOSE/SC_CLOSE), `keep_the_stand_in_up` when no
/// button is owed, `pin_taskbar_window` when the stored handle is dead. WHY destroy rather than
/// hide: the taskbar toolbar is bound to this window (cannot be removed and re-added) and its state
/// belongs to this window; the next pin creates a fresh window and toolbar.
/// SAFETY: `DestroyWindow` on this app's own window; the slot is cleared before the call.
pub(super) unsafe fn close_pin_taskbar() {
    let hwnd = PIN_TASKBAR_HWND.swap(0, Ordering::SeqCst);
    if hwnd == 0 {
        return;
    }

    pin_taskbar_mirror::stop_pin_mirror();
    pin_taskbar_mirror::forget_the_pin_picture();
    pin_taskbar_buttons::forget_media_toolbar();
    let _ = DestroyWindow(HWND(hwnd as *mut _));
}

/// Whether the stand-in is visible (`showing_taskbar_window().is_some()`): true for the mirroring
/// form and for the minimized put-away form (an iconic window is still `IsWindowVisible`).
///
/// Read by `pin_bubble.rs::restore_pin` before anything is hidden: `true` means the pin was put
/// away into the taskbar (restore keeps its stored box); `false` means the bubble (restore may
/// re-place through `placed_pin_box` when `PIN_BUBBLE_CARRIED` is set).
pub(super) fn pin_taskbar_is_showing() -> bool {
    showing_taskbar_window().is_some()
}

/// The stand-in's HWND if it exists and is visible (iconic counts as visible), else `None`.
/// Never creates the window: asking must not put up a taskbar button. Callers hand the window
/// chrome: title refresh, media-toolbar push, mirror sync (`pin_taskbar_mirror::sync_pin_mirror`).
pub(super) fn showing_taskbar_window() -> Option<HWND> {
    let hwnd = PIN_TASKBAR_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return None;
    }

    let hwnd = HWND(hwnd as *mut _);
    unsafe { IsWindowVisible(hwnd).as_bool().then_some(hwnd) }
}

/// Hide the round bubble and, when `!a_button_is_owed()`, the taskbar stand-in too (which also
/// stops the mirror). Shared by `pin_bubble.rs::restore_pin` and the `PinWindow` hide roads
/// (`pin_lifecycle.rs::hide_pin_windows`, `hide_pin_bubble`).
pub(super) fn hide_minimized_pin() {
    hide_pin_bubble();
    // The stand-in goes where no button is owed - the same rule as `show_pin_taskbar` and
    // `keep_the_stand_in_up` (`a_button_is_owed`): for an on-screen pin the stand-in is left up
    // and re-formed later (`show_pinned_window` -> `show_pin_taskbar`); for a gone or own-window
    // pin it is hidden here.
    if !a_button_is_owed() {
        unsafe { hide_pin_taskbar() };
    }
}

/// Style pair for the stand-in: `(WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX, WS_EX_APPWINDOW)`.
///
/// GOTCHA: no caption: the Shell draws the taskbar hover from the window itself, frame included,
/// so a caption is a native title bar drawn over the pin's picture (`pin_taskbar_mirror`); a
/// borderless popup's client area is the whole window.
/// WHY `WS_SYSMENU | WS_MINIMIZEBOX`: without a system menu the Shell gives the button no icon and
/// sends no `SC_MINIMIZE`/`SC_RESTORE` from the button menu (same pair as
/// `pin_real_window::real_pin_style` and the film host). `WS_EX_APPWINDOW` requests the button;
/// no `WS_EX_TOOLWINDOW` (that bit keeps other app windows out of the taskbar).
fn stand_in_style() -> (WINDOW_STYLE, WINDOW_EX_STYLE) {
    (WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX, WS_EX_APPWINDOW)
}

/// Whether the pin owes a taskbar button at all.
///
/// ORDER (first match wins): no pin -> false; collapsed into a Shell-minimized bubble -> true
/// (stand-in carries the button so the minimized bubble stays reachable, see
/// `pin_bubble::bubble_is_minimized`); own-window pin -> false (its own window/film host wears the
/// button, `pin_real_window`); collapsed into the round bubble -> false
/// (`pin_bubble::showing_bubble_window().is_some()`); otherwise true (on screen, regardless of
/// `Pin Mode -> Always On Top`).
fn a_button_is_owed() -> bool {
    if !pinned() {
        return false;
    }

    // A Shell-minimized bubble (Win+D / button minimize) is still looked for in the taskbar: the
    // stand-in supplies its button, minimized, until the Shell restores the bubble.
    if pin_is_collapsed() && pin_bubble::bubble_is_minimized() {
        return true;
    }

    // Own-window pin: its window (or film host) wears its own taskbar button, named after the
    // file; a stand-in would be a second button for one pin and a hover picture of a picture.
    // Film host stills come from `pin_film_host::keep_the_pins_picture_for_the_taskbar`.
    if pin_is_its_own_window() {
        return false;
    }

    if pin_is_collapsed() {
        // Put away: taskbar collapse leaves no bubble window; a showing bubble means the round-bubble
        // target (`collapse_pin_to`).
        return pin_bubble::showing_bubble_window().is_none();
    }

    true
}

/// Tick reconcile for the stand-in: destroy a visible stand-in when no button is owed, create it
/// when one is owed and none is showing, else repair its form (minimized iff `pin_is_collapsed()`).
///
/// Runs every preview-loop tick (`src/ui/preview_window/event_loop.rs::run_preview_window`)
/// because the Shell's button gestures (second click, `Win+M`, button menu Minimize) act on the
/// stand-in window, not the pin; a stand-in left in the wrong form freezes the hover on the frame
/// it went down with, and a dead HWND leaves no button at all.
/// CONTRACT: with a visible stand-in, returns early while `PREVIEW_HWND` is iconic (Shell
/// minimized the pin with the desktop).
pub(super) fn keep_the_stand_in_up() {
    if !a_button_is_owed() {
        // No button owed: destroy any stand-in still showing for the dead/put-away pin (covers
        // watchdog end and Shell gestures too, not only the close road); the next owed button
        // creates a fresh window.
        if showing_taskbar_window().is_some() {
            unsafe { close_pin_taskbar() };
        }

        return;
    }

    let Some(hwnd) = showing_taskbar_window() else {
        // No stand-in showing: show it in the form `show_pin_taskbar` derives from pin state.
        //
        // SAFETY: `show_pin_taskbar` only touches this app's own stand-in window (recreating a
        // dead handle through `pin_taskbar_window`).
        unsafe { show_pin_taskbar() };
        return;
    };

    // Preview window minimized with the desktop (Win+D / Show Desktop): leave the stand-in as it
    // is (the Shell holds the minimized frame; do not re-show or re-form it).
    let preview = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    if !preview.is_invalid() && unsafe { IsIconic(preview).as_bool() } {
        return;
    }

    // SAFETY: `IsIconic` only queries this app's own stand-in.
    let minimized = unsafe { IsIconic(hwnd).as_bool() };
    if minimized == pin_is_collapsed() {
        return;
    }

    // SAFETY: `show_pin_taskbar` only touches this app's own stand-in window.
    unsafe { show_pin_taskbar() };
}

/// The stand-in HWND: create it on first call, reuse it while `IsWindow`, recreate it after
/// anything destroyed it (Shell Close/restart, whatever took the window).
///
/// CONTRACT: the slot is updated only here and cleared by `close_pin_taskbar`; returns `None` if
/// `CreateWindowExW` or `GetModuleHandleW` fails. A dead stored handle is released through
/// `close_pin_taskbar()` first (mirror, picture, toolbar, slot) so the new window starts clean.
///
/// Style: borderless top-level `WS_POPUP`, not layered (content is DWM's mirror thumbnail), no
/// `WS_EX_TOOLWINDOW`, `WS_EX_APPWINDOW` for the taskbar button (see `stand_in_style`). Sets both
/// `WM_SETICON` sizes from `crate::app::app_icon::app_icon()` and opts into iconic stills
/// (`supply_the_stills_of_this_window()`); initial title is `TASKBAR_TITLE`.
/// SAFETY: creates a window of this app's own class on the calling thread.
pub(super) unsafe fn pin_taskbar_window() -> Option<HWND> {
    let existing = PIN_TASKBAR_HWND.load(Ordering::SeqCst);
    if existing != 0 {
        let existing = HWND(existing as *mut _);
        if IsWindow(existing).as_bool() {
            return Some(existing);
        }

        // Stale handle: release it the way Close does (mirror, picture, toolbar, slot) so the
        // window below is fresh (regression: a destroyed handle held for the run left no button).
        close_pin_taskbar();
    }

    let (style, ex_style) = stand_in_style();
    let hinstance = GetModuleHandleW(None).ok()?;
    let hwnd = CreateWindowExW(
        ex_style,
        PIN_TASKBAR_CLASS,
        TASKBAR_TITLE,
        style,
        TASKBAR_OFFSCREEN,
        TASKBAR_OFFSCREEN,
        1,
        1,
        None,
        None,
        hinstance,
        None,
    )
    .ok()?;

    PIN_TASKBAR_HWND.store(hwnd.0 as isize, Ordering::SeqCst);

    // Both icon sizes: ICON_SMALL is what the taskbar button draws, ICON_BIG what window listings
    // draw.
    let icon = unsafe { crate::app::app_icon::app_icon() };
    let icon = LPARAM(icon.0 as isize);
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_BIG as usize), icon) };
    let _ = unsafe { SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_SMALL as usize), icon) };

    // Opt in once at creation to supplying the taskbar iconic stills: what the still is gets
    // answered on the Shell's ask in `pin_taskbar_proc`; whether the Shell uses it is
    // `the_buttons_still_is_the_apps_own`.
    unsafe { supply_the_stills_of_this_window(hwnd) };

    Some(hwnd)
}

/// Set `DWMWA_HAS_ICONIC_BITMAP` on `hwnd` so the Shell asks this app for the taskbar button's
/// iconic thumbnail/live preview instead of falling back to the window icon.
///
/// Called once at creation by every window that can wear a taskbar button: the stand-in
/// (`pin_taskbar_window`), the pin's own window (`pin_real_window.rs`), the film host
/// (`pin_film_host.rs`), and the hover film host (`hover_film_host.rs`). The still comes from
/// `pin_taskbar_mirror::answer_a_thumbnail_ask`/`answer_a_live_preview_ask`; the forced-still
/// switch is `the_buttons_still_is_the_apps_own`.
/// SAFETY: `hwnd` is a window of this app's own; `DwmSetWindowAttribute` only writes the attribute.
pub(super) unsafe fn supply_the_stills_of_this_window(hwnd: HWND) {
    let supplies_its_own_still = BOOL(1);
    let _ = unsafe {
        DwmSetWindowAttribute(
            hwnd,
            DWMWA_HAS_ICONIC_BITMAP,
            &supplies_its_own_still as *const BOOL as *const core::ffi::c_void,
            std::mem::size_of::<BOOL>() as u32,
        )
    };
}

/// Ask the pin back after a Shell taskbar restore/minimize gesture on the stand-in.
///
/// CONTRACT: collapsed pin -> queue `PinCommand::Restore` and leave the stand-in up, because
/// `restore_pin` reads `pin_taskbar_is_showing()` (`from_taskbar`) before hiding anything and keeps
/// the pin's stored box. On-screen pin -> `pinned_window()` (`real_pin_window` or `PREVIEW_HWND`,
/// never the film host), `show_pinned_window` (paint + place at `band_place()`), `SetForegroundWindow`,
/// `place_pinned_siblings`.
/// SAFETY: operates on this app's own pin/stand-in windows.
unsafe fn handle_taskbar_restore() {
    // ORDER: do not hide the stand-in before asking the pin: `restore_pin` reads
    // `pin_taskbar_is_showing()` as `from_taskbar`; hiding it first would turn a taskbar restore
    // into a bubble restore and re-place the window via `placed_pin_box`.
    if pin_is_collapsed() {
        ask_pin(PinCommand::Restore);
    } else {
        // The window asked for is `pinned_window()`: the own pin window when
        // `pin_is_its_own_window()`, else `PREVIEW_HWND` - never the film host.
        let pin_hwnd = pinned_window();
        if !pin_hwnd.is_invalid() {
            // `show_pinned_window` paints and places the pin (a hidden/minimized pin is put up by
            // its paint: `UpdateLayeredWindow` swaps place, size and surface atomically, and
            // between calls a layered window shows its old surface stretched, see
            // `render_layered_preview_at`); `SetForegroundWindow` brings it to the front and
            // `place_pinned_siblings` re-places sibling windows (engine page, PDF viewer, etc.).
            show_pinned_window(pin_hwnd);
            let _ = SetForegroundWindow(pin_hwnd);
            place_pinned_siblings();
        }
    }
}

/// Stand-in window procedure: forwards taskbar-button gestures and media-button clicks to the pin
/// through `ask_pin`, and answers DWM's iconic still asks.
///
/// CONTRACT: `WM_SYSCOMMAND` `SC_RESTORE`/`SC_MINIMIZE` -> `handle_taskbar_restore` (`wparam`
/// masked with `0xFFF0`), `SC_CLOSE` and `WM_CLOSE` -> `close_pin_taskbar` + `ask_pin(Close)`;
/// `WM_COMMAND` -> `pin_taskbar_buttons::pin_media_button_click` -> `ask_pin`;
/// `WM_DWMSENDICONICTHUMBNAIL`/`WM_DWMSENDICONICLIVEPREVIEWBITMAP` -> `pin_taskbar_mirror`
/// answers; `WM_QUERYOPEN`/`WM_ACTIVATE` handled per arm below. Everything else goes to
/// `DefWindowProcW`.
/// SAFETY: `hwnd` is this app's own stand-in window.
pub(super) unsafe extern "system" fn pin_taskbar_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        // Taskbar hover toolbar button: the Shell sends WM_COMMAND to the window owning the
        // button; decode id + THBN_CLICKED through `pin_media_button_click` and queue the pin
        // command with `ask_pin` (same road as caption buttons); unknown ids hit DefWindowProcW.
        WM_COMMAND => {
            if let Some(command) = pin_media_button_click(wparam) {
                ask_pin(command);
                return LRESULT(0);
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_SYSCOMMAND => match (wparam.0 & 0xFFF0) as u32 {
            SC_RESTORE => {
                handle_taskbar_restore();
                LRESULT(0)
            }
            // Shell's Minimize on the button: treat as restore (ask the pin back) rather than let
            // DefWindowProcW minimize the stand-in out from under an on-screen pin, which leaves
            // the hover a picture of a minimized window (`keep_the_stand_in_up`).
            SC_MINIMIZE => {
                handle_taskbar_restore();
                LRESULT(0)
            }
            SC_CLOSE => {
                // Shell Close on the button: destroy the stand-in's state and ask the pin to close
                // (asking the pin alone would leave this Shell-listed window standing).
                close_pin_taskbar();
                ask_pin(PinCommand::Close);
                LRESULT(0)
            }
            _ => DefWindowProcW(hwnd, msg, wparam, lparam),
        },
        // Shell's ask for an iconic button's still: answer with PIN_PICTURE
        // (`pin_taskbar_mirror::answer_a_thumbnail_ask`); the live-preview ask below answers Aero
        // Peek from the same picture (`answer_a_live_preview_ask`).
        WM_DWMSENDICONICTHUMBNAIL => pin_taskbar_mirror::answer_a_thumbnail_ask(hwnd, lparam),
        WM_DWMSENDICONICLIVEPREVIEWBITMAP => pin_taskbar_mirror::answer_a_live_preview_ask(hwnd),
        // Shell asks an iconic window whether it may be opened before restoring it. The stand-in
        // never opens for the Shell: `handle_taskbar_restore` asks the pin back and the Shell gets
        // 0. Exception: while `ask_the_stand_in` runs (app's own ShowWindow on an iconic stand-in),
        // answer 1 so the window does open; answering 0 left it iconic and queued a pin restore
        // that undid the collapse.
        WM_QUERYOPEN => {
            if ASKING_THE_STAND_IN_UP.load(Ordering::SeqCst) {
                return LRESULT(1);
            }
            handle_taskbar_restore();
            LRESULT(0)
        }
        WM_ACTIVATE => {
            // `WA_ACTIVE` (low word; `WA_CLICKACTIVE` is not matched) on a stand-in whose pin is
            // not collapsed: the Shell activated an up stand-in instead of sending `SC_RESTORE`,
            // so ask the pin back. `WA_INACTIVE`, and any activation while `pin_is_collapsed()`,
            // do nothing: a collapse takes the pin's window off screen, Windows hands focus on,
            // and the stand-in just clicked can be activated - reading that as a click restored
            // the pin right behind the collapse (`collapse_pin_to`).
            if (wparam.0 & 0xFFFF) as u32 == WA_ACTIVE && !pin_is_collapsed() {
                handle_taskbar_restore();
            }
            LRESULT(0)
        }
        WM_CLOSE => {
            // Shell Close on the button (also Alt+F4): same two steps as `SC_CLOSE` above.
            close_pin_taskbar();
            ask_pin(PinCommand::Close);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Read the NUL-terminated UTF-16 title from `taskbar_title_for` as a Rust `String`
    /// (`from_utf16_lossy`, stopping at the first NUL).
    fn named(path: Option<&Path>) -> String {
        let units = taskbar_title_for(path);
        let end = units
            .iter()
            .position(|unit| *unit == 0)
            .unwrap_or(units.len());
        String::from_utf16_lossy(&units[..end])
    }

    /// Button title is the file name only (never its folder) and falls back to `Rust Preview`
    /// for `None`/empty paths; UTF-16 output ends with a NUL unit.
    #[test]
    fn the_button_names_the_file_the_pin_is_of() {
        assert_eq!(
            named(Some(Path::new("films/shark tale.mp4"))),
            "shark tale.mp4"
        );
        assert_eq!(
            named(Some(Path::new(""))),
            "Rust Preview",
            "a path with no name of its own is no file to name"
        );
        assert_eq!(named(None), "Rust Preview");
        assert_eq!(
            taskbar_title_for(None).last(),
            Some(&0),
            "and the field the Shell reads is terminated"
        );
    }
}
