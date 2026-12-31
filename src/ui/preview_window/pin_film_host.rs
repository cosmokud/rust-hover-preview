//! The top-level window a pinned film is drawn in (`RustHoverPreviewPinFilmHost`): owns the pin's
//! chrome and shows the film through the Shell's DWM thumbnail of the player's own window.
//!
//! INVARIANT: both engines are on one road. mpv is launched with no `--wid` and ffplay has no embed
//! switch, so each makes a top-level window of its own; the host registers a thumbnail of it
//! (`DwmRegisterThumbnail`, `pin_film_thumbnail`) into its own client. The host owns the pin's chrome
//! (`own_the_pin_window`), so Windows keeps the chrome above the host, hides it with the host and
//! keeps it out of Alt+Tab. A resize step moves this app's own host and re-points one thumbnail
//! rectangle (`pin_film_thumbnail::the_band_was_placed`); nothing asks the player's window for a box.
//! XREF: `ARCHITECTURE.md` "Pin mode -> The film road".
//!
//! WHY not the pin's own window: it carries the chrome and transport as well as the band, and a
//! thumbnail composes over its destination's whole client, children included, so the film would cover
//! the caption. The picture gets a host at the band's box (`the_film_host_box`).
//!
//! WHY presses are kept off the host by `WM_NCHITTEST` -> `HTTRANSPARENT` and not by `WS_DISABLED`: a
//! press on the picture is a press on the pin (the pin's layered band is hit-testable at alpha 1/255,
//! `fill_band_hit_testable`, and the pin is dragged by its film); `HTTRANSPARENT` is the documented
//! route for a mouse message to the window under this one in the same thread. A disabled host is
//! skipped by `WindowFromPoint`, but the Shell can neither activate nor minimize a disabled window,
//! and the host is the window the pair's taskbar button belongs to (`own_the_pin_window`). Measured:
//! a real click delivered nothing to the disabled host and the Shell re-activated the pin's chrome
//! (the host's owned window) instead, so the button only deactivated and re-activated the app.
//!
//! The host is an ordinary desktop window and that button is the toggle: activation gives the pin the
//! caret and leaves the foreground on the host (`answer_an_activation_of_the_host`); a second click
//! is the minimize (`answer_a_second_click_on_the_hosts_button`); a Shell minimize of the host or of
//! the chrome is the pin going away into the taskbar (`the_shell_put_the_host_down`,
//! `the_shell_put_the_chrome_down`); a Shell restore of either window is `the_pin_came_back`. An
//! owned window carries no taskbar button of its own, so a put-away pin is the host minimized, and
//! its hover still is captured before the pair goes down because the host's own rows are black behind
//! the film (`keep_the_pins_picture_for_the_taskbar`).
//!
//! The host outlives the player begun into it: a seek is mpv's own IPC and a step begins another
//! player behind the same host. It goes down with the pin (`take_down_the_pin_film_host`, called from
//! `pin_lifecycle::end_pin_beside_the_state`, `take_up_the_pin_film_host` and `show_pinned_window`).

use std::sync::atomic::{AtomicBool, AtomicIsize, AtomicU32, Ordering};
use std::sync::{Once, OnceLock};

use windows::core::w;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::PAINTSTRUCT;
use windows::Win32::Graphics::Gdi::{
    BeginPaint, EndPaint, FillRect, GetDC, GetStockObject, ReleaseDC, SetBrushOrgEx,
    SetStretchBltMode, StretchBlt, BLACK_BRUSH, HALFTONE, HBRUSH, NULL_BRUSH, SRCCOPY,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Input::KeyboardAndMouse::EnableWindow;
use windows::Win32::UI::WindowsAndMessaging::{
    BeginDeferWindowPos, CreateWindowExW, DefWindowProcW, DeferWindowPos, DestroyWindow,
    EndDeferWindowPos, FindWindowW, GetClientRect, GetForegroundWindow, GetWindowLongPtrW,
    GetWindowRect, GetWindowThreadProcessId, IsIconic, IsWindow, IsWindowVisible, RegisterClassExW,
    SendMessageW, SetWindowLongPtrW, SetWindowPos, ShowWindow, GWLP_HWNDPARENT, GWL_EXSTYLE,
    GWL_STYLE, HTTRANSPARENT, HWND_NOTOPMOST, HWND_TOPMOST, ICON_BIG, ICON_SMALL, SC_CLOSE,
    SC_MINIMIZE, SIZE_MINIMIZED, SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOCOPYBITS, SWP_NOMOVE,
    SWP_NOSIZE, SWP_NOZORDER, SW_HIDE, SW_SHOWNOACTIVATE, WA_ACTIVE, WA_CLICKACTIVE, WM_ACTIVATE,
    WM_ACTIVATEAPP, WM_CLOSE, WM_DPICHANGED, WM_DWMSENDICONICLIVEPREVIEWBITMAP,
    WM_DWMSENDICONICTHUMBNAIL, WM_ERASEBKGND, WM_NCHITTEST, WM_PAINT, WM_QUERYOPEN, WM_SETFOCUS,
    WM_SETICON, WM_SIZE, WM_SYSCOMMAND, WM_WINDOWPOSCHANGED, WNDCLASSEXW, WS_CLIPCHILDREN,
    WS_EX_APPWINDOW, WS_MINIMIZEBOX, WS_POPUP, WS_SYSMENU,
};

use super::pin_trace::{
    a_window_description, note_a_message_of_a_window, note_pin_trace, what_is_above, window_name,
};
use super::*;

/// Window class of the pin's film host (`RustHoverPreviewPinFilmHost`), registered in
/// `create_raw_host` with `the_default_answer`, `NULL_BRUSH` and the app icon.
/// WHY not the pin window's class: the host is a `WS_POPUP` top-level window whose proc is
/// `the_default_answer` -> `answer_a_host`, not `pin_real_window::window_proc` (and not a `WS_CHILD`).
const FILM_HOST_CLASS: windows::core::PCWSTR = w!("RustHoverPreviewPinFilmHost");

/// `WNDCLASSEXW::lpfnWndProc` for `FILM_HOST_CLASS`: `answer_a_host` first, else `DefWindowProcW`.
/// WHY shim: this bindings version exposes `DefWindowProcW` as a Rust-callable fn, so the class still
/// needs a system-ABI `unsafe extern "system" fn` pointer.
/// XREF: `answer_a_host` is the one answer both host classes owe (a promoted hover host is the pin's
/// host from then on); `hover_film_host::the_default_answer` routes to it too.
unsafe extern "system" fn the_default_answer(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if let Some(answer) = unsafe { answer_a_host(hwnd, msg, wparam, lparam) } {
        return answer;
    }

    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// What either host class answers before `DefWindowProcW`: the pin's own host and the hover's host
/// (which a pin promotes into its own rather than beginning a second player,
/// `promote_the_hover_film_host`).
/// WHY one function, not two procedures: a promoted hover host *is* the pin's host from then on, so
/// everything the pin's class owes — band erase, standing cover, Shell close, Shell minimize, second
/// click, restore, taskbar still — must be answered whichever class the window was made from.
/// SAFETY: the answers are those of a window of this app's own, asked from its own window procedure.
pub(super) unsafe fn answer_a_host(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> Option<LRESULT> {
    // ORDER: log before any handler answers — a click on the pair's taskbar button is assumed to
    // deliver an activation, `SC_MINIMIZE`, or `SIZE_MINIMIZED` (`the_shell_put_the_host_down`), and
    // the trace says which arrives and at which window (`note_a_message_of_a_window`; nothing is
    // answered differently for it). Only the pair's own host: `pinned() && film_host() == Some(hwnd)`.
    // A hover host wears no taskbar button and is nobody's click (`hover_film_host`).
    if pinned() && film_host() == Some(hwnd) {
        note_a_message_of_a_window("film host", hwnd, msg, wparam, lparam);
    }

    // ORDER: model bands answer before the film hit test below: `f3d_player::answer_a_models_band`
    // returns `HTCLIENT` for `WM_NCHITTEST` and consumes press/drag/release so a hand on a scene turns
    // the model instead of dragging the pin (`None` for every non-model pin).
    if film_host() == Some(hwnd) {
        if let Some(answer) = unsafe { f3d_player::answer_a_models_band(hwnd, msg, wparam, lparam) }
        {
            return Some(answer);
        }
    }

    // `WM_NCHITTEST` -> `HTTRANSPARENT` for the pin's own host only: the documented route for a mouse
    // message to the window under this one in the same thread. The pin's layered window stands over
    // the host (`own_the_pin_window`) and claims its band with alpha 1/255 (`fill_band_hit_testable`),
    // so a press on the band is the pin's (it drags the pin); this arm routes a press that does reach
    // the host on instead of letting the host take it.
    // WHY not `WS_DISABLED` (the old tool): a disabled window is skipped by `WindowFromPoint`, but the
    // Shell can neither activate nor minimize it, and the host is the window the pair's taskbar button
    // belongs to (`own_the_pin_window`). Measured: a real click delivered nothing to the disabled host
    // and the Shell re-activated the pin's chrome (the host's owned window) instead, so the button
    // only deactivated and re-activated the app.
    // GOTCHA: the hover's host is never this window (`film_host() == Some(hwnd)` is false for it); it
    // stays disabled and out of everything a button is (`hover_film_host::create`).
    if msg == WM_NCHITTEST && film_host() == Some(hwnd) {
        return Some(LRESULT(HTTRANSPARENT as isize));
    }

    // The band behind the picture is painted here, not by the class: both host classes register
    // `NULL_BRUSH` (`create_raw_host`, `hover_film_host::create`), so
    // `paint_the_host_behind_the_film` is the one hand that fills the client. Returning 1 ("handled")
    // keeps `DefWindowProcW` from erasing the same pixels a second time.
    if msg == WM_ERASEBKGND {
        unsafe { paint_the_host_behind_the_film(hwnd, HDC(wparam.0 as *mut _)) };
        return Some(LRESULT(1));
    }

    // A standing cover owns `WM_PAINT` (`answer_the_paint_of_a_cover`: draws the retained frame,
    // re-cropped to the current client, returns 0).
    if let Some(answer) = unsafe { answer_the_paint_of_a_cover(hwnd, msg) } {
        return Some(answer);
    }

    if let Some(answer) = answer_the_hosts_close(msg, wparam) {
        return Some(answer);
    }

    // Shell minimize of the pair's host (`the_shell_put_the_host_down`): queue
    // `MinimizeTo(Taskbar)` and return 0 so `DefWindowProcW` does not put the window down behind the
    // pin's state. WHY queued: collapsing in the window proc would take the pin's lock, hand a
    // keyboard back and capture the taskbar still from inside a message about this very window; the
    // loop's `Minimize → To Taskbar` road collapses with the state that says so. Only when
    // `the_host_wears_the_pins_button` (host is the pair's button window, pin live, own window, not
    // collapsed, no put-down in flight); otherwise falls through to the default answer.
    if the_shell_put_the_host_down(msg, wparam) {
        // Trace the decision: pair's button, or a window of the user's own going down with the desktop.
        let wears_the_button = the_host_wears_the_pins_button(hwnd);
        note_pin_trace!(
            "film host decision the shell's minimize: {}",
            if wears_the_button {
                "the host wears the button, the taskbar minimize is queued"
            } else {
                "refused, this is not the window the button is worn by"
            }
        );
        if wears_the_button {
            ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
            return Some(LRESULT(0));
        }
    }

    // ORDER: before the activation handover below — a `WM_ACTIVATE` on the pair's button window while
    // the pin already holds the keyboard is the second click (minimize), not a caret handover
    // (`answer_a_second_click_on_the_hosts_button`).
    if let Some(answer) = answer_a_second_click_on_the_hosts_button(hwnd, msg, wparam) {
        return Some(answer);
    }

    // An activation of the host is a request for the pin: the host is the pair's Shell-listed window
    // and wears its taskbar button under either Always On Top setting (`own_the_pin_window`), so the
    // activation a button click delivers is answered by putting the caret in the pin
    // (`answer_an_activation_of_the_host`).
    if let Some(answer) =
        unsafe { answer_an_activation_of_the_host(hwnd, msg, wparam, &Win32PinWindow) }
    {
        return Some(answer);
    }

    // ORDER: note the restore before `the_pin_came_back` asks `CameBack` — the restore's own message
    // storm must be recorded first so `the_restore_is_settling` does not read its activations as the
    // user's next click (`note_the_restore_the_shell_made`). `the_pin_came_back` fires on
    // `WM_SIZE`/`SIZE_RESTORED` while the pin is collapsed, its own window is visible, and no
    // put-down of this app's is in flight (`pin_lifecycle::the_pin_came_back`).
    note_the_restore_the_shell_made(msg, wparam);
    the_pin_came_back(hwnd, msg, wparam);

    // Shell iconic-button asks, answered from `PIN_PICTURE` — the still captured before the pair went
    // down (`keep_the_pins_picture_for_the_taskbar`); both aspect-fit the same picture.
    if msg == WM_DWMSENDICONICTHUMBNAIL {
        return Some(unsafe { pin_taskbar_mirror::answer_a_thumbnail_ask(hwnd, lparam) });
    }
    if msg == WM_DWMSENDICONICLIVEPREVIEWBITMAP {
        return Some(unsafe { pin_taskbar_mirror::answer_a_live_preview_ask(hwnd) });
    }

    // GOTCHA: host moves/rescales (Win+Shift+Arrow, Aero Snap) arrive here; the sync moves the pin and
    // the `syncing_pair` guard breaks the WM_WINDOWPOSCHANGED echo (`sync_pin_with_film_host_position`).
    if msg == WM_WINDOWPOSCHANGED && film_host() == Some(hwnd) {
        unsafe { sync_pin_with_film_host_position(hwnd) };
        return None;
    }

    // ORDER: apply Windows' suggested DPI rect to the host first, then sync the pin to it.
    if msg == WM_DPICHANGED && film_host() == Some(hwnd) {
        let suggested_rect = unsafe { *(lparam.0 as *const RECT) };
        unsafe {
            let _ = SetWindowPos(
                hwnd,
                HWND::default(),
                suggested_rect.left,
                suggested_rect.top,
                suggested_rect.right - suggested_rect.left,
                suggested_rect.bottom - suggested_rect.top,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
            sync_pin_with_film_host_position(hwnd);
        }
        return Some(LRESULT(0));
    }

    None
}

/// Shell close of a host (`WM_CLOSE`, or `WM_SYSCOMMAND`/`SC_CLOSE` masked with `0xFFF0`): swallowed
/// (`Some(0)`) so `DefWindowProcW` never destroys the host — destroying it would take the pin's owned
/// chrome with it under a pin state that still believes a pin is up.
/// CONTRACT: when `pinned()`, the close is forwarded to the pin's own road
/// (`window_proc::close_asked_of_the_window`: `PinCommand::Close` when detached, else
/// `request_pin_end`); the host goes down in the pin's teardown (`take_down_the_pin_film_host`).
/// A hover host (not `pinned()`) has its close swallowed with no ask. Returns `None` otherwise.
fn answer_the_hosts_close(msg: u32, wparam: WPARAM) -> Option<LRESULT> {
    if msg != WM_CLOSE && !(msg == WM_SYSCOMMAND && (wparam.0 & 0xFFF0) as u32 == SC_CLOSE) {
        return None;
    }

    if pinned() {
        super::window_proc::close_asked_of_the_window();
    }
    Some(LRESULT(0))
}

/// Whether `msg` is the Shell putting the pair's button window down: `WM_SYSCOMMAND`/`SC_MINIMIZE`
/// (button press on the active window, `Win`+`D`) or `WM_SIZE`/`SIZE_MINIMIZED` (any
/// `ShowWindow(SW_MINIMIZE)`).
/// CONTRACT: `SC_MINIMIZE` is masked with `0xFFF0` — the low 4 bits are Shell flags, same as
/// `SC_CLOSE` above. Callers: `answer_a_host` (host arm), `the_shell_put_the_chrome_down`.
/// XREF: the restore half is `the_shell_brought_the_host_back`; `pin_lifecycle::the_pin_came_back`.
fn the_shell_put_the_host_down(msg: u32, wparam: WPARAM) -> bool {
    (msg == WM_SYSCOMMAND && (wparam.0 & 0xFFF0) as u32 == SC_MINIMIZE)
        || (msg == WM_SIZE && wparam.0 as u32 == SIZE_MINIMIZED)
}

/// UNIT: ms (250). How long a Shell restore of the host is read as that restore's own message storm:
/// `WM_QUERYOPEN`, the Shell activation, `SIZE_RESTORED`, and caret-handover activations between
/// chrome and host (measured within ~30 ms). A hand's next click on the same button is hundreds of ms
/// away. WHY a clock, not a state: no later message clears it; `the_restore_is_settling` clears a note
/// that has run out.
const RESTORE_SETTLE: Duration = Duration::from_millis(250);

/// Timing notes for taskbar/shell activation disambiguation on the film host, guarded by
/// `HOST_TIMING`. Each `*_since` is the instant its note was taken; the reader clears it once its
/// settle has run out.
#[derive(Default)]
struct HostTiming {
    /// `note_the_restore_the_shell_made` -> `the_restore_is_settling` (`RESTORE_SETTLE`).
    restored_by_shell_since: Option<Instant>,
    /// `note_the_app_was_taken_away_while_the_pin_held_the_keyboard` ->
    /// `the_app_was_taken_away_while_the_pin_held_the_keyboard` (`TAKEN_AWAY_WITH_THE_CARET_SETTLE`).
    taken_away_with_caret_since: Option<Instant>,
    /// `note_the_app_moved_the_caret` -> `the_app_moved_the_caret_just_now` (`CARET_MOVED_SETTLE`).
    caret_moved_since: Option<Instant>,
}

static HOST_TIMING: Mutex<HostTiming> = Mutex::new(HostTiming {
    restored_by_shell_since: None,
    taken_away_with_caret_since: None,
    caret_moved_since: None,
});

/// Whether `msg` is the Shell bringing the host back from the taskbar (restore half of
/// `the_shell_put_the_host_down`): `WM_QUERYOPEN` (only ever sent to a minimized window), or
/// `WM_SIZE`/`SIZE_RESTORED` with `pin_is_collapsed()` (a put-away pin; `CameBack` ends that state)
/// and `!the_pin_is_being_put_down()` (this app's own `ShowWindow(SW_MINIMIZE)` can leave a
/// `SIZE_RESTORED` behind it on the way down, `pin_bubble::the_pin_is_being_put_down`).
fn the_shell_brought_the_host_back(msg: u32, wparam: WPARAM) -> bool {
    msg == WM_QUERYOPEN
        || (msg == WM_SIZE
            && wparam.0 as u32 == SIZE_RESTORED
            && pin_is_collapsed()
            && !the_pin_is_being_put_down())
}

/// Note a Shell restore of the host (`the_shell_brought_the_host_back`) in
/// `HOST_TIMING.restored_by_shell_since` so the restore's own activations are not read as the user's
/// next click (`the_restore_is_settling`). Any other message leaves the note untouched.
fn note_the_restore_the_shell_made(msg: u32, wparam: WPARAM) {
    if !the_shell_brought_the_host_back(msg, wparam) {
        return;
    }
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.restored_by_shell_since = Some(Instant::now());
    }
}

/// Whether a Shell restore of the host is still inside `RESTORE_SETTLE` — the restore's own activation
/// storm rather than the user's next click on the pair's button.
/// CONTRACT: true while `restored_by_shell_since` is younger than `RESTORE_SETTLE`; an expired note is
/// cleared here and false returned, so a finished restore cannot shadow a real click.
/// Callers: `answer_a_second_click_on_the_hosts_button`, `answer_a_click_on_the_chromes_button`.
fn the_restore_is_settling() -> bool {
    let Ok(mut timing) = HOST_TIMING.lock() else {
        return false;
    };
    let Some(since) = timing.restored_by_shell_since else {
        return false;
    };
    if since.elapsed() < RESTORE_SETTLE {
        return true;
    }
    timing.restored_by_shell_since = None;
    false
}

/// Test-only: overwrite `HOST_TIMING.restored_by_shell_since` (`None` clears) so tests need not wait
/// out `RESTORE_SETTLE` (`the_restore_is_settling`).
#[cfg(test)]
pub(super) fn stand_the_restore_noted_at(since: Option<Instant>) {
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.restored_by_shell_since = since;
    }
}

/// UNIT: ms (200). How long a taskbar take-away of this app while the pin held the keyboard
/// (`note_the_app_was_taken_away_while_the_pin_held_the_keyboard`) is read as the first half of a
/// press on the pair's button.
/// WHY: a press on the button while the pin is in front takes the app away and gives it straight
/// back (measured: `WM_ACTIVATEAPP(0)`, then `WM_ACTIVATEAPP(1)`/`WA_ACTIVE` ~14 ms later); a hand's
/// next click is hundreds of ms away. The reader clears a note that has run out.
const TAKEN_AWAY_WITH_THE_CARET_SETTLE: Duration = Duration::from_millis(200);

/// Cache of `the_taskbars_thread`: thread id of `Shell_TrayWnd`, asked once per run (`OnceLock`).
static THE_TASKBARS_THREAD: OnceLock<Option<u32>> = OnceLock::new();

/// Thread id of the Shell's taskbar (`Shell_TrayWnd`), asked once and cached in `THE_TASKBARS_THREAD`.
/// WHY: `WM_ACTIVATEAPP`'s `lParam` is the thread id of the other side of the switch, and only the
/// taskbar's id marks a take-away as a press on the pair's button
/// (`note_the_app_was_taken_away_while_the_pin_held_the_keyboard`). `FindWindowW` is a cross-process
/// lookup, so it is never asked on the message path; a Shell restart takes a new thread id this run
/// will not recognise (button unread rather than a lookup per message).
/// CONTRACT: `None` when there is no taskbar or its thread id is 0; callers then note no take-away.
/// Test seam: non-zero `HOST_ATOMICS.taskbars_thread_stood` wins (`stand_the_taskbars_thread_at`).
fn the_taskbars_thread() -> Option<u32> {
    // Test seam: a non-zero stand replaces the desktop answer whole (`stand_the_taskbars_thread_at`).
    #[cfg(test)]
    {
        let stood = HOST_ATOMICS.taskbars_thread_stood.load(Ordering::SeqCst);
        if stood != 0 {
            return Some(stood);
        }
    }

    *THE_TASKBARS_THREAD.get_or_init(|| unsafe {
        let taskbar = FindWindowW(w!("Shell_TrayWnd"), PCWSTR::null()).ok()?;
        let thread = GetWindowThreadProcessId(taskbar, None);
        (thread != 0).then_some(thread)
    })
}

/// Note a `WM_ACTIVATEAPP(0)` that the taskbar gave this app while the pin held the keyboard: the
/// first half of a press on the pair's button while the pin is in front. The Shell cannot put the
/// pin's window down, so it deactivates the app and gives it straight back; that blink is the whole
/// click (`the_app_was_taken_away_while_the_pin_held_the_keyboard`).
/// ORDER: the caret is read at the take-away, not at the activation — Windows removes the caret with
/// the app (measured: `WM_ACTIVATEAPP(0)` with `focus=pin`, `WM_KILLFOCUS` ~3 ms later, then
/// `WM_ACTIVATEAPP(1)` with `GetFocus()` empty and the chrome's `WA_ACTIVE`). A take-away with the
/// caret anywhere else is noted as nothing, which keeps a click that only brings the pin forward from
/// behind the handover.
/// GOTCHA: the take-away is also asked *who* took it — `lParam` is the other side's thread id, and a
/// non-taskbar thread (an Alt-Tab, another program) or an unknown one (`the_taskbars_thread` returns
/// `None`) leaves no note, so the button's press is simply unread (the pin is not put away).
/// Called from the chrome's procedure (`window_proc::window_proc`), because the chrome is the window
/// the Shell drives on this road; a real click on the host's own button has been traced deactivating
/// and re-activating the pin's window and handing the host nothing.
pub(super) fn note_the_app_was_taken_away_while_the_pin_held_the_keyboard(
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) {
    if msg != WM_ACTIVATEAPP || wparam.0 != 0 || !pin_is_focused() {
        return;
    }
    // GOTCHA: `WM_ACTIVATEAPP` lParam is the other side's thread id; only the taskbar's is a click on
    // the pair's button (an Alt-Tab or other program is not).
    if Some(lparam.0 as u32) != the_taskbars_thread() {
        return;
    }
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.taken_away_with_caret_since = Some(Instant::now());
    }
}

/// Whether the taskbar took this app away while the pin held the keyboard
/// (`note_the_app_was_taken_away_while_the_pin_held_the_keyboard`) and that note is still inside
/// `TAKEN_AWAY_WITH_THE_CARET_SETTLE`: the one signature of a press on the pair's button that reaches
/// the pin's chrome instead of the host.
/// WHY the caret is the note's, not this reading's: Windows removes the caret with the app and returns
/// it only after the chrome is activated, so `GetFocus()` here is empty on every click; the note
/// records that the caret was in the pin at the take-away.
/// CONTRACT: an expired note is cleared here and false returned. An Alt-Tab back has no note (or an
/// expired one); an Alt-Tab round trip inside a settle left no note at all because its `lParam` thread
/// was not the taskbar's (`the_taskbars_thread`).
fn the_app_was_taken_away_while_the_pin_held_the_keyboard() -> bool {
    let Ok(mut timing) = HOST_TIMING.lock() else {
        return false;
    };
    let Some(since) = timing.taken_away_with_caret_since else {
        return false;
    };
    if since.elapsed() < TAKEN_AWAY_WITH_THE_CARET_SETTLE {
        return true;
    }
    timing.taken_away_with_caret_since = None;
    false
}

/// UNIT: ms (100). How long after `note_the_app_moved_the_caret` an activation is attributed to this
/// app's own caret move (it lands during the ask or its posted message), not to a press on the pair's
/// button (a hand's next click is hundreds of ms away).
const CARET_MOVED_SETTLE: Duration = Duration::from_millis(100);

/// Note that this app is moving the caret itself (`pin_model::pin_take_focus`,
/// `pin_model::pin_take_the_caret`): the activation that follows is the app's own, not a press on the
/// pair's button (`the_app_moved_the_caret_just_now`).
/// ORDER: before the ask — `SetForegroundWindow` delivers the pin chrome's activation before it
/// returns, so a note taken after would land after the message it exists for.
pub(super) fn note_the_app_moved_the_caret() {
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.caret_moved_since = Some(Instant::now());
    }
}

/// Whether this app moved the caret itself inside `CARET_MOVED_SETTLE` (`note_the_app_moved_the_caret`
/// from `pin_model::pin_take_focus` / `pin_take_the_caret`): an activation now is the app's own ask, not
/// a press on the pair's button (read as a click, a press on the pin would put the pin away).
/// CONTRACT: an expired note is cleared here and false returned.
fn the_app_moved_the_caret_just_now() -> bool {
    let Ok(mut timing) = HOST_TIMING.lock() else {
        return false;
    };
    let Some(since) = timing.caret_moved_since else {
        return false;
    };
    if since.elapsed() < CARET_MOVED_SETTLE {
        return true;
    }
    timing.caret_moved_since = None;
    false
}

/// Test-only: overwrite `HOST_TIMING.taken_away_with_caret_since` (`None` clears). A `Some` stands the
/// whole fact — a taskbar take-away made while the pin held the caret
/// (`the_app_was_taken_away_while_the_pin_held_the_keyboard`).
#[cfg(test)]
pub(super) fn stand_the_app_taken_away_with_the_caret_at(since: Option<Instant>) {
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.taken_away_with_caret_since = since;
    }
}

/// Test-only: stand `thread` (`None` = 0 = no stand) in `HOST_ATOMICS.taskbars_thread_stood`, which
/// `the_taskbars_thread` returns ahead of the desktop lookup.
#[cfg(test)]
pub(super) fn stand_the_taskbars_thread_at(thread: Option<u32>) {
    HOST_ATOMICS
        .taskbars_thread_stood
        .store(thread.unwrap_or(0), Ordering::SeqCst);
}

/// Test-only: overwrite `HOST_TIMING.caret_moved_since` (`None` clears) for
/// `the_app_moved_the_caret_just_now`.
#[cfg(test)]
pub(super) fn stand_the_caret_moved_at(since: Option<Instant>) {
    if let Ok(mut timing) = HOST_TIMING.lock() {
        timing.caret_moved_since = since;
    }
}

/// Whether a minimize of this window is the pin's own going away:
/// `film_host() == Some(hwnd) && the_chrome_wears_the_pins_button()`.
/// WHY: the pair wears its taskbar button under either `Pin Mode → Always On Top` setting
/// (`own_the_pin_window`), so a Shell minimize on the host (`Win`+`D` or the button's own) is the
/// pin's put-away (`the_button_follows_the_screen`).
/// GOTCHA: a pin already collapsed or being put down is nothing to put away — a collapse sets
/// `collapsed` before it asks the window down (`pin_bubble::collapse_pin_to`), and
/// `pin_bubble::the_pin_is_being_put_down` marks this app's own `ShowWindow(SW_MINIMIZE)` messages.
fn the_host_wears_the_pins_button(hwnd: HWND) -> bool {
    film_host() == Some(hwnd) && the_chrome_wears_the_pins_button()
}

/// Whether a minimize of the pin's chrome is the pair's button being pressed:
/// `film_host().is_some() && pinned() && pin_is_its_own_window() && !pin_is_collapsed()
/// && !the_pin_is_being_put_down()` (the gate of `the_host_wears_the_pins_button` without the window).
/// GOTCHA: the Shell sometimes lists and drives the chrome too (an owned, non-tool-window
/// `WS_EX_APPWINDOW` popup; a real click has been seen deactivating and re-activating it), so
/// whichever window of the pair the Shell puts down must reach the same pin state and collapse
/// (`the_shell_put_the_chrome_down`).
pub(super) fn the_chrome_wears_the_pins_button() -> bool {
    film_host().is_some()
        && pinned()
        && pin_is_its_own_window()
        && !pin_is_collapsed()
        && !the_pin_is_being_put_down()
}

/// `the_shell_put_the_host_down(msg, wparam) && the_chrome_wears_the_pins_button()`: the chrome's arm
/// of the same Shell put-down; `window_proc::window_proc` queues `MinimizeTo(Taskbar)` and returns 0
/// on true, so whichever window of the pair the Shell puts down the pin goes away once.
pub(super) fn the_shell_put_the_chrome_down(msg: u32, wparam: WPARAM) -> bool {
    the_shell_put_the_host_down(msg, wparam) && the_chrome_wears_the_pins_button()
}

/// Whether `msg` is the second click on the pair's taskbar button: `WM_ACTIVATE` with low word
/// `WA_ACTIVE | WA_CLICKACTIVE` while `pin_is_focused()`, `the_host_wears_the_pins_button(hwnd)` and
/// `!the_restore_is_settling()`. On match: traces, queues `MinimizeTo(Taskbar)` and returns `Some(0)`;
/// otherwise `None` (tracing a refused `WM_ACTIVATE` via `why_the_second_click_was_not_the_toggle`).
/// WHY: the host is the window the pair's button belongs to under either Always On Top setting
/// (`own_the_pin_window`), so the Shell activates it on every click. First click (pin holds no
/// keyboard) is the caret handover (`answer_an_activation_of_the_host`); a second click (pin already
/// holds the keyboard) is the window's own button clicked while the user is in it = minimize, the
/// toggle this pair was missing. The same button restores via `the_pin_came_back`.
/// GOTCHA: always `MinimizeTo(Taskbar)`, whatever `Pin Mode → Minimize to` says — a bubble collapse
/// hides the host (`pin_bubble::hide_pinned_siblings`) and a hidden window has no button to bring the
/// pin back.
/// GOTCHA: a Shell restore's activation storm lands with the pin up and focused (the second-click
/// state); `the_restore_is_settling` refuses those clicks. A click with `pin_is_focused()` false is
/// the handover, not a toggle.
fn answer_a_second_click_on_the_hosts_button(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
) -> Option<LRESULT> {
    if msg != WM_ACTIVATE
        || !matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE)
        || !pin_is_focused()
        || !the_host_wears_the_pins_button(hwnd)
        || the_restore_is_settling()
    {
        // Trace only the toggle's message (`WM_ACTIVATE`): this proc sees every host message, and
        // which check refused is what makes one click's log decisive
        // (`why_the_second_click_was_not_the_toggle`).
        if msg == WM_ACTIVATE {
            note_pin_trace!(
                "film host decision a second click on the button: refused, {}",
                why_the_second_click_was_not_the_toggle(hwnd, wparam)
            );
        }
        return None;
    }

    note_pin_trace!(
        "film host decision a second click on the button: the taskbar minimize is queued"
    );
    ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
    // Return 0: the pin already holds the keyboard; the click asked for the window to go away.
    Some(LRESULT(0))
}

/// Trace wording for which check of `answer_a_second_click_on_the_hosts_button` refused: "not an
/// activation" (`!matches!(low word, WA_ACTIVE | WA_CLICKACTIVE)`); "the pin holds no keyboard"
/// (`!pin_is_focused()`); "not the button's host" (`film_host() != Some(hwnd) ||
/// !pin_is_its_own_window()`); "the pin is away/always-on-top" (`!the_host_wears_the_pins_button` —
/// stale label: the gate no longer reads Always On Top, it means not live, collapsed or being put
/// down); else
/// "the click that restored the pin" (`the_restore_is_settling`).
/// INVARIANT: decides nothing; re-asks the gate's facts in the gate's order, only after a refusal. If
/// they ever disagree, the gate is authoritative.
fn why_the_second_click_was_not_the_toggle(hwnd: HWND, wparam: WPARAM) -> &'static str {
    if !matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE) {
        return "not an activation";
    }

    if !pin_is_focused() {
        return "the pin holds no keyboard";
    }

    if film_host() != Some(hwnd) || !pin_is_its_own_window() {
        return "not the button's host";
    }

    if !the_host_wears_the_pins_button(hwnd) {
        return "the pin is away/always-on-top";
    }

    "the click that restored the pin"
}

/// Chrome-road arm for a press on the pair's taskbar button while the pin is in front: the same
/// `MinimizeTo(Taskbar)` the host's second click queues.
/// CONTRACT: matches `WM_ACTIVATE` with low word `WA_ACTIVE | WA_CLICKACTIVE` when
/// `the_chrome_wears_the_pins_button()`, `the_app_was_taken_away_while_the_pin_held_the_keyboard()`,
/// `!the_app_moved_the_caret_just_now()` and `!the_restore_is_settling()`; on match traces, queues
/// `MinimizeTo(Taskbar)` and returns `Some(0)`. Every other message returns `None`.
/// WHY this road: the host is the pair's listed window under either Always On Top setting
/// (`own_the_pin_window`), yet a real click on the button has been traced deactivating/re-activating
/// the pin's chrome and handing the host nothing — the Shell fell back to the window already in front
/// (one it cannot put down). That blink is the click
/// (`note_the_app_was_taken_away_while_the_pin_held_the_keyboard`).
/// WHY the note's caret: `GetFocus()` here is empty — Windows removes the caret with the app and
/// returns it only after the chrome is activated; the note recorded that the caret was in the pin.
/// WHY refusals: the app's own caret moves (`pin_model::pin_take_focus`, `pin_take_the_caret`) and a
/// restore's activation storm (`the_restore_is_settling`) are not clicks on the button; a refused
/// `WM_ACTIVATE` is traced with its reason (`why_the_click_on_the_chromes_button_was_not_the_toggle`).
/// WHY queued: the collapse belongs to the loop on `pin_bubble::collapse_pin_to`'s `Minimize → To
/// Taskbar` road — collapsing inside the window proc would take the pin's lock from inside a message
/// about the window and put the window down behind the pin state.
pub(super) fn answer_a_click_on_the_chromes_button(msg: u32, wparam: WPARAM) -> Option<LRESULT> {
    // UNIT: WM_ACTIVATE wParam low word = activation state (high word = minimized flag); read the low
    // word only, as the host's own second click does.
    if msg != WM_ACTIVATE
        || !matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE)
        || !the_chrome_wears_the_pins_button()
        || !the_app_was_taken_away_while_the_pin_held_the_keyboard()
        || the_app_moved_the_caret_just_now()
        || the_restore_is_settling()
    {
        // Trace only the toggle's message (`WM_ACTIVATE`): the chrome proc sees every pin message, and
        // which check refused is what makes one click's log decisive
        // (`why_the_click_on_the_chromes_button_was_not_the_toggle`).
        if msg == WM_ACTIVATE {
            note_pin_trace!(
                "pin decision a click on the chrome's button: refused, {}",
                why_the_click_on_the_chromes_button_was_not_the_toggle(wparam)
            );
        }
        return None;
    }

    note_pin_trace!("pin decision a click on the chrome's button: the taskbar minimize is queued");
    ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
    // Return 0: the click is the button's; the window it reached is one the Shell could not put down.
    Some(LRESULT(0))
}

/// Trace wording for which check of `answer_a_click_on_the_chromes_button` refused: "not an
/// activation"; "the pin is away/always-on-top" (`!the_chrome_wears_the_pins_button()` — stale label:
/// the gate no longer reads Always On Top, it means not live, not own-window, collapsed or being put
/// down); "the taskbar did not
/// take the app away while the pin held the keyboard"; "the app moved the caret"; else "the click that
/// restored the pin" (`the_restore_is_settling`).
/// INVARIANT: decides nothing; re-asks the gate's facts in the gate's order after a refusal; the gate
/// is authoritative if they disagree.
fn why_the_click_on_the_chromes_button_was_not_the_toggle(wparam: WPARAM) -> &'static str {
    if !matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE) {
        return "not an activation";
    }

    if !the_chrome_wears_the_pins_button() {
        return "the pin is away/always-on-top";
    }

    if !the_app_was_taken_away_while_the_pin_held_the_keyboard() {
        return "the taskbar did not take the app away while the pin held the keyboard";
    }

    if the_app_moved_the_caret_just_now() {
        return "the app moved the caret";
    }

    "the click that restored the pin"
}

/// Activation of the pin's host: put the caret in the pin and leave the foreground on the host.
/// CONTRACT: matches `WM_ACTIVATE` (low word `WA_ACTIVE | WA_CLICKACTIVE`) or `WM_SETFOCUS` when
/// `film_host() == Some(hwnd) && pinned() && pin_is_its_own_window()`; otherwise `None`. If
/// `pin_is_focused()` already, traces the refusal and returns `None` (only once per activation); else
/// traces, calls `pin_model::pin_take_the_caret(pinned_window(), window)` and returns `Some(0)`.
/// WHY caret only: the host is the pair's Shell-listed window and wears the pair's taskbar button
/// under either Always On Top setting (`own_the_pin_window`), so the Shell activates it on a click.
/// Handing the foreground to the pin would leave `GetForegroundWindow()` off the host and the Shell's
/// next click could not minimize it (the toggle dead again). The caret suffices: `GetFocus()` is the
/// pin, so the pin's own `WM_KEYDOWN` answers its keys, and the low-level key hook sees the host as
/// foreground, gets no pin from `key_input::the_pin_of_the_window` and passes the key on to the focus
/// window (`pin_model::pin_take_the_caret`).
/// WHY host `WM_SETFOCUS` too: an enabled host receives the caret on activation before this moves it.
/// `window` is the `PinWindow` seam so tests can read the ask back.
pub(super) unsafe fn answer_an_activation_of_the_host(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    window: &dyn PinWindow,
) -> Option<LRESULT> {
    let activated = match msg {
        // UNIT: WM_ACTIVATE low word = activation state (high word = minimized flag); a minimized
        // window coming back is the same request.
        WM_ACTIVATE => matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE),
        WM_SETFOCUS => true,
        _ => false,
    };
    if !activated || film_host() != Some(hwnd) || !pinned() || !pin_is_its_own_window() {
        return None;
    }

    // A caret already in the pin means this is not the handover (the button's own minimize is asked
    // before this, `answer_a_second_click_on_the_hosts_button`); trace the refusal.
    if pin_is_focused() {
        note_pin_trace!(
            "film host decision an activation of the host: refused, the pin already holds the keyboard"
        );
        return None;
    }

    note_pin_trace!(
        "film host decision an activation of the host: the pin takes the caret, the foreground is left \
         on the host"
    );
    unsafe { pin_take_the_caret(pinned_window(), window) };
    Some(LRESULT(0))
}

/// Whether a resize drag is in flight: `pin_window::pin_state_try()` -> `pin.dragging.action` is
/// `PinDragAction::Resize`.
/// CONTRACT: lock-free try — `pin_state_try` returns `None` while the pin lock is held (caller may be
/// inside the tick's own pass), answered false rather than waited on.
/// XREF: gates `pin_film_thumbnail::{place_the_source_when_the_player_answers, hand_the_picture_over,
/// the_pictures_area}` — no source placement, picture handover or player pipe read during a drag.
pub(super) fn a_resize_drag_is_live() -> bool {
    pin_window::pin_state_try()
        .and_then(|pinned| pinned.pin().map(|pin| pin.dragging))
        .flatten()
        .is_some_and(|drag| matches!(drag.action, PinDragAction::Resize(_)))
}

/// A standing cover (`the_cover_stands()`, set by `put_the_cover_in`) answers `WM_PAINT` itself:
/// `BeginPaint`, `paint_the_cover` (re-crops the retained frame to the current client), `EndPaint`,
/// `Some(0)`. `None` for any other message or when no cover stands.
/// XREF: the erase side is `paint_the_host_behind_the_film`'s early return; both host classes route
/// here (`answer_a_host`), so a promoted hover host's cover is answered too
/// (`promote_the_hover_film_host`).
/// SAFETY: `hwnd` is this app's own host window, painted from its own window procedure.
pub(super) unsafe fn answer_the_paint_of_a_cover(hwnd: HWND, msg: u32) -> Option<LRESULT> {
    if msg != WM_PAINT || !the_cover_stands() {
        return None;
    }
    let mut paint = PAINTSTRUCT::default();
    // SAFETY: `dc` is from `BeginPaint(hwnd, ..)` on this window and is released by the matching
    // `EndPaint` below.
    let dc = unsafe { BeginPaint(hwnd, &mut paint) };
    if !dc.is_invalid() {
        unsafe { paint_the_cover(hwnd, dc) };
    }
    unsafe {
        let _ = EndPaint(hwnd, &paint);
    };
    Some(LRESULT(0))
}

/// Fill the host's whole client black behind the film; no-op while a cover stands.
///
/// WHY: the film itself is composed over this client by the Shell's thumbnail of the player's
/// window; an unpainted client (or one painted only in the letterbox bars) shows the desktop
/// through the pin. The fill is visible only until the Shell composes, or while the source is not
/// drawing (`pin_film_thumbnail::settle_the_registration`).
/// XREF: `answer_a_host` (`WM_ERASEBKGND`) covers both host classes (pin's and promoted hover's,
/// see `hover_film_host`); `erase_the_host_before_the_show` calls it with a client DC pre-show.
pub(super) unsafe fn paint_the_host_behind_the_film(host: HWND, dc: HDC) {
    // INVARIANT: a standing cover suppresses the erase (a still must never be painted black);
    // the cfg(test) `host_erases` count below skips this early return too.
    if the_cover_stands() {
        return;
    }
    #[cfg(test)]
    HOST_ATOMICS.host_erases.fetch_add(1, Ordering::SeqCst);
    let mut client = RECT::default();
    if unsafe { GetClientRect(host, &mut client) }.is_err() {
        return;
    }

    // SAFETY: BLACK_BRUSH is a stock object this app neither made nor owns; `client` is the rect
    // just read; a stale DC makes FillRect fail rather than fault.
    let brush = HBRUSH(unsafe { GetStockObject(BLACK_BRUSH) }.0);
    unsafe { FillRect(dc, &client, brush) };
}

/// One still frame retained as the host's cover until the replacement registration takes the box
/// (`pin_film_thumbnail::stand_the_still` -> `put_the_cover_in`).
/// UNIT: BGRA, `width` x `height`, 4 bytes/pixel, captured from the outgoing player's source window
/// (`pin_film_thumbnail::capture_the_sources_dc`).
/// WHY bytes, not `DibSurface`: `CoverFrame` lives in a `static`, so it must be `Send`; a DIB's
/// device context is not. `paint_the_cover` creates, fills and drops its own `DibSurface` per paint.
struct CoverFrame {
    pixels: Vec<u8>,
    width: u32,
    height: u32,
}

/// Mutex-guarded overlay state for the film host: retained `CoverFrame` and (cfg(test)) last crop.
struct HostOverlay {
    cover: Option<CoverFrame>,
    #[cfg(test)]
    cover_crop: Option<(i32, i32, i32, i32)>,
}

static HOST_OVERLAY: Mutex<HostOverlay> = Mutex::new(HostOverlay {
    cover: None,
    #[cfg(test)]
    cover_crop: None,
});

/// Whether a retained cover is standing (`HOST_OVERLAY.cover.is_some()`). Global, not host-scoped;
/// set only by `put_the_cover_in` after its `film_host()` check; cleared by `put_the_cover_away`.
pub(super) fn the_cover_stands() -> bool {
    HOST_OVERLAY.lock().is_ok_and(|held| held.cover.is_some())
}

/// Retain `pixels` as the host's cover; false (and no change) unless `host == film_host()`.
/// CONTRACT: rejects `host != film_host()`, `width == 0`, `height == 0`, and
/// `pixels.len() < width * height * 4` (BGRA); longer buffers are accepted.
/// WHY host check: a still decoded for a host that has since gone or been replaced must not become
/// the cover; a stale cover left standing would suppress the next host's black erase.
/// WHY length check: the frame comes out of a captured child process window; a short one paints as
/// a smear rather than a picture.
pub(super) fn put_the_cover_in(host: HWND, pixels: Vec<u8>, width: u32, height: u32) -> bool {
    if film_host() != Some(host)
        || width == 0
        || height == 0
        || pixels.len() < width as usize * height as usize * 4
    {
        return false;
    }
    match HOST_OVERLAY.lock() {
        Ok(mut held) => {
            held.cover = Some(CoverFrame {
                pixels,
                width,
                height,
            });
            true
        }
        Err(_) => false,
    }
}

/// Drop the retained cover; no-op if unset.
/// Callers: `pin_film_thumbnail::hand_the_picture_over` (registration took the box),
/// `take_the_film_off_the_band`, `take_down_the_pin_film_host`, `hover_film_host` hide.
pub(super) fn put_the_cover_away() {
    if let Ok(mut held) = HOST_OVERLAY.lock() {
        held.cover = None;
    }
}

/// Fill the host's client black while it is still hidden, before a hidden->visible show.
/// WHY: a window that has painted nothing composes as what is behind it, and a host's first
/// composition precedes its first `WM_PAINT`; with the pin's band a cutout over the host, that
/// first frame would show the desktop inside the pin (first pin of a run, every fresh host).
/// GOTCHA: uses `GetDC(host)` directly instead of a paint or `WM_ERASEBKGND` — a hidden window's
/// invalidation is only painted after the show, one frame too late for the band behind it.
/// XREF: `set_the_pin_film_host_visible`, `take_up_the_pin_film_host` (hidden->visible only).
unsafe fn erase_the_host_before_the_show(host: HWND) {
    let dc = unsafe { GetDC(host) };
    if dc.is_invalid() {
        return;
    }
    unsafe { paint_the_host_behind_the_film(host, dc) };
    unsafe {
        let _ = ReleaseDC(host, dc);
    };
}

/// Draw the retained cover into `dc`, cropped to the host's current client with
/// `pin_film_thumbnail::the_pictures_crop` (the same centred crop the registration samples).
/// CONTRACT: returns the crop `(left, top, width, height)` on success, `None` if no client rect,
/// no cover, no surface or the blit fails; records the crop in `HOST_OVERLAY.cover_crop` (test).
/// Safety: `dc` is a device context for `host`.
pub(super) unsafe fn paint_the_cover(host: HWND, dc: HDC) -> Option<(i32, i32, i32, i32)> {
    let mut client = RECT::default();
    if unsafe { GetClientRect(host, &mut client) }.is_err() {
        return None;
    }
    let (width, height) = (client.right - client.left, client.bottom - client.top);
    if width <= 0 || height <= 0 {
        return None;
    }
    #[cfg_attr(not(test), allow(unused_mut))]
    let mut held = HOST_OVERLAY.lock().ok()?;
    let cover = held.cover.as_ref()?;
    let (left, top, crop_width, crop_height) = super::pin_film_thumbnail::the_pictures_crop(
        (cover.width as i32, cover.height as i32),
        (width, height),
        Some(width as f64 / height as f64),
    )
    .0;
    let surface = DibSurface::create(cover.width, cover.height)?;
    let length = cover.width as usize * cover.height as usize * 4;
    // SAFETY: `surface` is this call's own DIB of `cover.width` x `cover.height` BGRA, and
    // `put_the_cover_in` checked `pixels.len() >= width * height * 4`.
    unsafe { std::ptr::copy_nonoverlapping(cover.pixels.as_ptr(), surface.bits(), length) };
    // SAFETY: `dc` is the host's live context and `surface.dc` is this call's; one SRCCOPY blit.
    let painted = unsafe {
        let _ = SetStretchBltMode(dc, HALFTONE);
        // GOTCHA: HALFTONE measures the destination from the brush origin; pin it to (0, 0).
        let _ = SetBrushOrgEx(dc, 0, 0, None);
        StretchBlt(
            dc,
            0,
            0,
            width,
            height,
            surface.dc,
            left,
            top,
            crop_width,
            crop_height,
            SRCCOPY,
        )
        .as_bool()
    };
    #[cfg(test)]
    {
        held.cover_crop = Some((left, top, crop_width, crop_height));
    }
    painted.then_some((left, top, crop_width, crop_height))
}

/// Test accessor: crop `(left, top, width, height)` recorded by the last successful
/// `paint_the_cover` (`None` before one).
#[cfg(test)]
pub(super) fn the_covers_crop() -> Option<(i32, i32, i32, i32)> {
    HOST_OVERLAY.lock().ok().and_then(|held| held.cover_crop)
}

/// `Once` guard for registering `FILM_HOST_CLASS`, done in `create_raw_host`.
static FILM_HOST_CLASS_REGISTERED: Once = Once::new();

/// Lock-free atomics for the active pin film host; cfg(test) counters included.
struct HostAtomics {
    host: AtomicIsize,
    player: AtomicU32,
    presented_pid: AtomicU32,
    holds_the_band: AtomicBool,
    band_repaint_owed: AtomicBool,
    syncing_pair: AtomicBool,
    #[cfg(test)]
    host_erases: AtomicU32,
    #[cfg(test)]
    host_hides_asked: AtomicU32,
    #[cfg(test)]
    taskbars_thread_stood: AtomicU32,
}

impl HostAtomics {
    const fn new() -> Self {
        Self {
            host: AtomicIsize::new(0),
            player: AtomicU32::new(0),
            presented_pid: AtomicU32::new(0),
            holds_the_band: AtomicBool::new(false),
            band_repaint_owed: AtomicBool::new(false),
            syncing_pair: AtomicBool::new(false),
            #[cfg(test)]
            host_erases: AtomicU32::new(0),
            #[cfg(test)]
            host_hides_asked: AtomicU32::new(0),
            #[cfg(test)]
            taskbars_thread_stood: AtomicU32::new(0),
        }
    }
}

static HOST_ATOMICS: HostAtomics = HostAtomics::new();

/// Mutex-guarded pin film host metadata: hosted player file, trace dedup latches, handover state,
/// cached player picture probe.
#[derive(Default)]
struct HostMeta {
    player_file: Option<(u32, PathBuf)>,
    last_hosted_drawing: Option<HostedDrawingTrace>,
    last_host_show: Option<(isize, bool)>,
    pin_handover_since: Option<Instant>,
    pin_handover_hover: Option<FrozenHover>,
    players_picture: Option<ThePlayersPicture>,
}

static HOST_META: Mutex<HostMeta> = Mutex::new(HostMeta {
    player_file: None,
    last_hosted_drawing: None,
    last_host_show: None,
    pin_handover_since: None,
    pin_handover_hover: None,
    players_picture: None,
});

/// Test reset: zeroes every `HOST_ATOMICS` field and resets `HOST_TIMING`, `HOST_OVERLAY` and
/// `HOST_META` to defaults.
#[cfg(test)]
#[allow(dead_code)]
pub(super) fn reset_host_state() {
    HOST_ATOMICS.host.store(0, Ordering::SeqCst);
    HOST_ATOMICS.player.store(0, Ordering::SeqCst);
    HOST_ATOMICS.presented_pid.store(0, Ordering::SeqCst);
    HOST_ATOMICS.holds_the_band.store(false, Ordering::SeqCst);
    HOST_ATOMICS
        .band_repaint_owed
        .store(false, Ordering::SeqCst);
    HOST_ATOMICS.syncing_pair.store(false, Ordering::SeqCst);
    HOST_ATOMICS.host_erases.store(0, Ordering::SeqCst);
    HOST_ATOMICS.host_hides_asked.store(0, Ordering::SeqCst);
    HOST_ATOMICS
        .taskbars_thread_stood
        .store(0, Ordering::SeqCst);
    if let Ok(mut timing) = HOST_TIMING.lock() {
        *timing = HostTiming::default();
    }
    if let Ok(mut overlay) = HOST_OVERLAY.lock() {
        overlay.cover = None;
        overlay.cover_crop = None;
    }
    if let Ok(mut meta) = HOST_META.lock() {
        *meta = HostMeta::default();
    }
}

/// Test accessor: number of erase attempts past the cover gate (`paint_the_host_behind_the_film`).
#[cfg(test)]
pub(super) fn host_erases() -> u32 {
    HOST_ATOMICS.host_erases.load(Ordering::SeqCst)
}

/// Current pin film host HWND, or `None` while `HOST_ATOMICS.host == 0`.
pub(super) fn film_host() -> Option<HWND> {
    let host = HOST_ATOMICS.host.load(Ordering::SeqCst);
    (host != 0).then_some(HWND(host as *mut _))
}

/// Whether the pin's paint must fill the band opaque black because the host standing in it has
/// nothing to show.
/// CONTRACT: `holds_the_band && film_host().is_some_and(|host| !IsWindowVisible(host) ||
/// (!the_cover_stands() && !the_host_is_drawing()))`.
/// XREF: `paint.rs` band arm picks opaque black over the alpha-1 claim on this answer.
pub(super) fn the_band_is_a_standing_host() -> bool {
    HOST_ATOMICS.holds_the_band.load(Ordering::SeqCst)
        && film_host().is_some_and(|host| {
            // INVARIANT: a hidden host is composed as nothing, so a registration in it is not a
            // picture on the desktop and the band over it would show the desktop. Covers the
            // interval after the pin is shown (`show_pinned_window`) while the host waits for the
            // film to draw (`video_playback::ensure_video_window_topmost` shows it).
            !unsafe { IsWindowVisible(host) }.as_bool()
                || (!the_cover_stands() && !the_host_is_drawing())
        })
}

/// Whether the pin is up with no film host at all (`pinned() && film_host().is_none()`).
/// WHY: a take-up/adoption may show the pin before the hover's host is promoted into it, and a
/// film pin can have no host yet; nothing of this app's stands behind the band then, so it is a
/// hole onto the desktop. `paint.rs` fills opaque black for it, and `promote_the_hover_film_host`
/// calls `the_band_owes_a_repaint` so the black is replaced once the picture is there.
/// GOTCHA: lock-free (`pinned()` + atomic load); called from `paint.rs` while it holds
/// `CURRENT_MEDIA`.
pub(super) fn the_band_has_no_host() -> bool {
    pinned() && film_host().is_none()
}

/// Claim the band for the host (`holds_the_band = true`); callers `take_up_the_pin_film_host`,
/// `promote_the_hover_film_host`, and `set_the_pin_film_host_visible` on a show.
fn claim_the_band_for_the_host() {
    HOST_ATOMICS.holds_the_band.store(true, Ordering::SeqCst);
}

/// Mark the pin's host as holding the band and owe a repaint when the claim was newly taken.
/// CONTRACT: sets `holds_the_band`; on a false->true transition also calls `the_band_owes_a_repaint`.
/// Callers: `pin_film_thumbnail::settle_the_registration`, `hand_the_picture_over`.
pub(super) fn note_the_band_has_a_picture() {
    if !HOST_ATOMICS.holds_the_band.swap(true, Ordering::SeqCst) {
        // INVARIANT: only false->true repaints — the earlier band paint (hole/black/claim) predates
        // the picture; consecutive pictures keep the existing claim (`the_band_owes_a_repaint`).
        the_band_owes_a_repaint();
    }
}

/// Release the band claim (`holds_the_band = false`) without owing a repaint.
/// Callers: `take_the_film_off_the_band` (owes the repaint itself) and `take_down_the_pin_film_host`.
fn release_the_band() {
    HOST_ATOMICS.holds_the_band.store(false, Ordering::SeqCst);
}

/// Flag the pinned band as owing one repaint (`band_repaint_owed = true`; sticky until consumed).
/// WHY: the band's pixels are a function of what stands in the host, and a film drawn by a player
/// moves no frame of this app's, so without this debt the wait-time paint would stay the last
/// word (`paint.rs` host arm). A flag rather than a posted message so any thread can set it
/// without knowing the loop's channel; `src/ui/preview_window/event_loop.rs` consumes it on the
/// tick via `take_the_band_repaint` and calls `render_layered_preview`.
pub(super) fn the_band_owes_a_repaint() {
    HOST_ATOMICS.band_repaint_owed.store(true, Ordering::SeqCst);
}

/// Consume the band repaint debt (`band_repaint_owed.swap(false)`); true = one repaint is owed.
/// Caller: `src/ui/preview_window/event_loop.rs` tick -> `render_layered_preview`.
pub(super) fn take_the_band_repaint() -> bool {
    HOST_ATOMICS.band_repaint_owed.swap(false, Ordering::SeqCst)
}

/// Whether a film begun over the band may keep the current picture on screen:
/// `film_host().is_some() && (the_host_is_drawing() || the_cover_stands())`.
/// WHY asked of the standing picture, not the newest player: during a step's wait `VIDEO_PID` and
/// `hosted_player_pid()` may name the replacement that has not drawn yet while the registration
/// still draws the previous film, or a cover still stands.
/// Caller: `pin_install.rs::swap_pinned_media` (`keeping_the_picture`).
pub(super) fn the_picture_stands_to_keep() -> bool {
    film_host().is_some() && (the_host_is_drawing() || the_cover_stands())
}

/// Pid of the player whose source the Shell is drawing into the film host
/// (`pin_film_thumbnail::the_standing_source_process`), or `0` when there is no host or the
/// picture is this app's still of an already-ended player.
/// Caller: `pin_install.rs::swap_pinned_media` (`0` = nothing to hold paused).
pub(super) fn the_player_on_the_band() -> u32 {
    film_host()
        .and_then(pin_film_thumbnail::the_standing_source_process)
        .unwrap_or(0)
}

/// Pid of the player recorded as attached to the pin's film host (`HOST_ATOMICS.player`), or
/// `None` while 0.
/// CONTRACT: set by `note_hosted_player`; cleared by `take_the_film_off_the_band`,
/// `take_down_the_pin_film_host` and `reset_host_state`; read to tell the pin's hosted player from
/// any other player (`ffplay_window::host_for_a_hosted_player`, `pin_chrome_layout`, `f3d_player`).
pub(super) fn hosted_player_pid() -> Option<u32> {
    let player = HOST_ATOMICS.player.load(Ordering::SeqCst);
    (player != 0).then_some(player)
}

/// Record `pid` as the player begun into the film host, and the file it was begun for.
/// CONTRACT: stores `player = pid`; sets `HOST_META.player_file = Some((pid, path))` iff
/// `pid != 0` and `path` is `Some`; clears `presented_pid` (first-frame latch) and `VIDEO_HWND`.
/// Called at spawn sites: `video_playback.rs`, `f3d_player.rs`,
/// `adopt_a_stranded_ffplay_into_the_pin_host`.
/// WHY the file is recorded with the player instead of read from the pin's media: during a swap the
/// pin still shows the outgoing file while the new player is already spawned; the source placement
/// asks what the *player* is showing (`the_hosted_players_file`), or the box and the picture would
/// wait on each other (`pin_film_thumbnail::the_films_own_size`).
/// A record with `pid == 0` carries no file (what a take-down leaves).
pub(super) fn note_hosted_player(pid: u32, path: Option<&Path>) {
    HOST_ATOMICS.player.store(pid, Ordering::SeqCst);
    if let Ok(mut meta) = HOST_META.lock() {
        meta.player_file = path
            .filter(|_| pid != 0)
            .map(|path| (pid, path.to_path_buf()));
    }
    HOST_ATOMICS.presented_pid.store(0, Ordering::SeqCst);
    // INVARIANT: a new hosted player resets the first-frame latch (`presented_pid`) and clears any
    // published top-level `VIDEO_HWND` — a hosted player has no desktop window to publish.
    VIDEO_HWND.store(0, Ordering::SeqCst);
}

/// Clone of the file player `pid` was begun for, if `HOST_META.player_file` names `pid`.
/// Answers what this player is showing during a swap's wait, before the pin's media changes
/// (`pin_film_thumbnail::the_film_the_player_plays` -> `the_films_own_size`).
pub(super) fn the_hosted_players_file(pid: u32) -> Option<PathBuf> {
    let meta = HOST_META.lock().ok()?;
    meta.player_file
        .as_ref()
        .filter(|(player, _)| *player == pid)
        .map(|(_, path)| path.clone())
}

/// Whether an FFmpeg player's film is kept in the pin's film host:
/// `the_film_is_shown_in_a_host(path, kind) && video_route(path) == VideoRoute::Ffplay`.
/// CONTRACT: bool (not Option); true only on the pin's own-window ffplay road. mpv, f3d, hover and
/// preview-window launches return false (mpv asks `the_film_is_shown_in_a_host` directly).
/// WHY launch-time: the ffplay command line (`-noborder`, born size) follows this answer, not host
/// existence; a player begun before the host exists is adopted when the host appears
/// (`ffplay_window::host_for_a_hosted_player`).
pub(super) fn the_pins_film_is_kept_in_its_host(path: &Path, kind: Option<MediaType>) -> bool {
    the_film_is_shown_in_a_host(path, kind) && video_route(path) == VideoRoute::Ffplay
}

/// Whether the pin's chrome window is owned by a film host (`film_host().is_some()`); the host is
/// then the Shell-listed window for the pair instead of the chrome (`own_the_pin_window`).
pub(super) fn the_pins_chrome_is_owned() -> bool {
    film_host().is_some()
}

/// The window that carries the pair's band: the film host when the chrome is owned, else `pin`.
/// WHY: Windows keeps an owned window in its owner's band — the owner moved to topmost lifts the
/// chrome with it, the owner taken out drops it (measured). Asking the band of the chrome alone
/// splits the pair: chrome in front (transparent, taking every press) over the film still behind
/// another program. XREF: `place_the_pin_in_the_band`.
pub(super) fn the_pin_window_that_holds_the_band(pin: HWND) -> HWND {
    the_pins_chrome_is_owned()
        .then(film_host)
        .flatten()
        .unwrap_or(pin)
}

/// Commit `window` (owner/host) and `pin` (owned chrome) to `after` in one HDWP transaction so the
/// pin's alpha-1 cutouts never compose without the host behind them; falls back to individual
/// `SetWindowPos` calls when `BeginDeferWindowPos`/`DeferWindowPos`/`EndDeferWindowPos` fails.
/// ORDER: `window` is deferred before `pin`; after a successful commit `SetWindowPos(window, pin)`
/// puts the host directly behind the chrome inside the band. The fallback leaves both at `after`
/// (pin inserted above host). Both windows are this app's own; no cross-process call.
unsafe fn place_pair_in_band_atomic(window: HWND, pin: HWND, after: HWND) {
    let flags = SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE;
    // ORDER: defer `window` (owner/host) before `pin` (owned/chrome) so Win32's owned-above-owner
    // rule cannot block moving `pin` behind a cover window; after the commit,
    // `SetWindowPos(window, pin, ...)` puts `window` directly behind `pin`.
    let committed = BeginDeferWindowPos(2)
        .and_then(|hdwp| DeferWindowPos(hdwp, window, after, 0, 0, 0, 0, flags))
        .and_then(|hdwp| DeferWindowPos(hdwp, pin, after, 0, 0, 0, 0, flags))
        .and_then(|hdwp| EndDeferWindowPos(hdwp))
        .is_ok();
    if !committed {
        let _ = SetWindowPos(window, after, 0, 0, 0, 0, flags);
        let _ = SetWindowPos(pin, after, 0, 0, 0, 0, flags);
        return;
    }
    let _ = SetWindowPos(window, pin, 0, 0, 0, 0, flags);
}

/// Move the pair to band `after` (`HWND_TOPMOST`, `HWND_NOTOPMOST`, or an ordering HWND): the
/// window that holds the band (`the_pin_window_that_holds_the_band`) and, when distinct, the chrome.
/// CONTRACT: `after == HWND_TOPMOST` re-asks topmost for both windows when either fails
/// `pin_lifecycle::window_holds_the_topmost_band`: places `HWND_NOTOPMOST` then `HWND_TOPMOST`.
/// WHY: the desktop can accept a band assignment without applying it to a window not yet laid out
/// (one shown this moment) — measured: chrome in the band, host out of it. This is the one place
/// that re-asks a missed topmost band; `raise_pinned_preview` does not.
/// WHY both windows: an owned window out of its owner's band can be left behind ordinary windows
/// (measured: a pin promoted from a hover had `HWND_NOTOPMOST` and was never re-asked).
/// Traces one `band <after> asked of <hwnd>` per window placed; when `pin_trace::wanted()`, also
/// `band placed: above=... foreground=...`.
pub(super) unsafe fn place_the_pin_in_the_band(pin: HWND, after: HWND) {
    let window = the_pin_window_that_holds_the_band(pin);

    if window != pin && !pin.is_invalid() {
        place_pair_in_band_atomic(window, pin, after);
        // One trace line per window placed, so runs and tests assert the requested band rather than
        // infer it (`the_host_has_appeared`).
        note_pin_trace!("band {:?} asked of {:?}", after, window);
        note_pin_trace!("band {:?} asked of {:?}", after, pin);

        if after == HWND_TOPMOST
            && (!pin_lifecycle::window_holds_the_topmost_band(window)
                || !pin_lifecycle::window_holds_the_topmost_band(pin))
        {
            place_pair_in_band_atomic(window, pin, HWND_NOTOPMOST);
            place_pair_in_band_atomic(window, pin, HWND_TOPMOST);
        }
    } else {
        let flags = SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE;
        let _ = SetWindowPos(window, after, 0, 0, 0, 0, flags);
        note_pin_trace!("band {:?} asked of {:?}", after, window);

        if after == HWND_TOPMOST && !pin_lifecycle::window_holds_the_topmost_band(window) {
            let _ = SetWindowPos(window, HWND_NOTOPMOST, 0, 0, 0, 0, flags);
            let _ = SetWindowPos(window, HWND_TOPMOST, 0, 0, 0, 0, flags);
        }
    }

    // Trace where the placement left the pair beside the window that had the foreground: a band
    // write is the one road that can come over whatever the user is working in
    // (`pin_trace::what_is_above`).
    if pin_trace::wanted() {
        note_pin_trace!(
            "band placed: above={} foreground={}",
            what_is_above(pin),
            // SAFETY: `GetForegroundWindow` has no preconditions; null is described as "none".
            a_window_description(unsafe { GetForegroundWindow() })
        );
    }
}

/// Write the pair's `WS_EX_APPWINDOW` taskbar-button bits for a host show/hide transition.
/// CONTRACT: `the_host_is_up` is whether the host is (or is about to be) on screen. With a host:
/// host gets `true`, chrome gets `!the_host_is_up`; with no host: chrome gets `true`.
/// Callers pass the post-op host visibility: `set_the_pin_film_host_visible` (true before a show,
/// false after a hide), `take_up_the_pin_film_host` / `promote_the_hover_film_host` (true), and
/// `pin_lifecycle.rs::show_pinned_window` (current `IsWindowVisible(host)`).
/// WHY: the button follows the Shell-listed window — the host while it is up (the chrome is owned
/// by it, `own_the_pin_window`), the chrome while the host is down (a swap hides the host for the
/// wait of the next player, `take_the_film_off_the_band`; an owned window of a hidden owner wears
/// no button, so the pin would vanish from the taskbar until
/// `video_playback::ensure_video_window_topmost` shows the host again). Both Always On Top settings
/// keep the button (`pin_taskbar::a_button_is_owed`); the row changes only the band.
/// GOTCHA: no hide/show here. `pin_real_window::write_the_pin_window_appwindow` updates the ex
/// style live (style write + `SWP_FRAMECHANGED`, and `ITaskbarList` `AddTab`/`DeleteTab` when
/// visible);
/// hide/re-show to force the Shell to re-read would flash a live video host.
pub(super) unsafe fn the_button_follows_the_screen(the_host_is_up: bool) {
    let Some(pin) = pin_real_window::real_pin_window() else {
        return;
    };
    match film_host() {
        Some(host) => {
            unsafe { pin_real_window::write_the_pin_window_appwindow(host, true) };
            unsafe { pin_real_window::write_the_pin_window_appwindow(pin, !the_host_is_up) };
        }
        // No host: the chrome itself is the listed window and wears the button.
        None => unsafe { pin_real_window::write_the_pin_window_appwindow(pin, true) },
    }
}

/// Re-write the pair's `WS_EX_APPWINDOW` bits after the `Pin Mode -> Always On Top` row changed.
/// CONTRACT: `host_is_up = film_host().is_some_and(IsWindowVisible)`; chrome gets `!host_is_up`;
/// host gets `true` when present. No show/hide is paid: `set_the_pin_window_appwindow` is an
/// alias of `pin_real_window::write_the_pin_window_appwindow` (live ex-style write +
/// `SWP_FRAMECHANGED` + taskbar tab sync when visible).
/// WHY: Always On Top never removes the taskbar button — both settings keep one
/// (`pin_taskbar::a_button_is_owed`); the row changes the band only.
/// Caller: `src/ui/preview_window/event_loop.rs::apply_pin_topmost_change`.
pub(super) unsafe fn the_button_follows_the_setting() {
    let host_is_up = film_host().is_some_and(|host| unsafe { IsWindowVisible(host) }.as_bool());
    let Some(pin) = pin_real_window::real_pin_window() else {
        return;
    };
    // Live ex-style write; no show is paid (see `write_the_pin_window_appwindow`).
    unsafe { pin_real_window::set_the_pin_window_appwindow(pin, !host_is_up) };
    if let Some(host) = film_host() {
        unsafe { pin_real_window::set_the_pin_window_appwindow(host, true) };
    }
}

/// Record an unhosted FFmpeg player so the host monitor adopts its window when it appears.
/// CONTRACT: true after `note_hosted_player(pid, Some(path))` iff `pid != 0` and
/// `video_route(path) == VideoRoute::Ffplay`; false with no state change otherwise.
/// Caller: `pin_playback.rs::begin_the_adopted_film_in_the_host`; adoption:
/// `ffplay_window::host_for_a_hosted_player`.
pub(super) fn adopt_a_stranded_ffplay_into_the_pin_host(pid: u32, path: &Path) -> bool {
    if pid == 0 || video_route(path) != VideoRoute::Ffplay {
        return false;
    }
    note_hosted_player(pid, Some(path));
    true
}

/// Whether this file's picture is drawn in a film host this app owns rather than in a top-level
/// player window.
/// CONTRACT: requires `pin_is_its_own_window()`; resolves kind as `kind.or_else(current_media_type)`
/// — `Video` and `video_route(path)` in `{Mpv, Ffplay}`, or `Model` and
/// `crate::formats::f3d_render::available()`; every other kind/route is false.
/// WHY route, not process: the launch decides where the picture is drawn
/// (`video_playback.rs::start_video_playback`).
pub(super) fn the_film_is_shown_in_a_host(path: &Path, kind: Option<MediaType>) -> bool {
    // GOTCHA: audio is played by FFmpeg too and would match the Video routes; the match on
    // `MediaType::Video` keeps sound off every host road (`MediaType::is_audio`).
    pin_is_its_own_window()
        && match kind.or_else(current_media_type) {
            Some(MediaType::Video) => {
                matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay)
            }
            // Model: f3d draws it in its own process window; hosted only when f3d is installed
            // (`crate::formats::f3d_render::available`), else the file has no preview.
            Some(MediaType::Model) => f3d_render::available(),
            _ => false,
        }
}

/// Host placement rectangle `(x, y, width, height)` from `content` (`ScreenRegion`
/// left, top, right, bottom); UNIT: screen pixels, width/height clamped to >= 1.
fn the_film_host_box(content: ScreenRegion) -> (i32, i32, i32, i32) {
    (
        content.0,
        content.1,
        (content.2 - content.0).max(1),
        (content.3 - content.1).max(1),
    )
}

/// Make the pin's chrome window owned by the film host (or give it back to the Shell) and keep the
/// pair's button bits and band consistent.
/// CONTRACT: owner = `film_host()` when `owned`, else `None`, written to `GWLP_HWNDPARENT` only on
/// change. `WS_EX_APPWINDOW`: chrome `!owned`, host `true` if present
/// (`pin_real_window::write_the_pin_window_appwindow`). Then both are put in `band_place()` via
/// `place_pair_in_band_atomic` (owned, host present) or the chrome alone gets `SetWindowPos`.
/// WHY ownership: an owned window is not listed in the taskbar/Alt+Tab, hides with its owner and
/// stands above it — the chrome leaves Shell listings while the host carries the pair's button
/// (`real_pin_style`).
/// GOTCHA: the band is rewritten on every call because changing the owner keeps the old band
/// (measured); a pin left `HWND_NOTOPMOST` here stayed behind Explorer under Always On Top.
/// Same-process calls on this app's own windows; no lock held across them.
unsafe fn own_the_pin_window(owned: bool) {
    let Some(pin) = pin_real_window::real_pin_window() else {
        return;
    };
    let owner = if owned { film_host() } else { None }.map_or(0, |owner| owner.0 as isize);
    if unsafe { GetWindowLongPtrW(pin, GWLP_HWNDPARENT) } != owner {
        unsafe { SetWindowLongPtrW(pin, GWLP_HWNDPARENT, owner) };
    }

    // CONTRACT: the host wears the button while it owns the pin (both Always On Top settings, see
    // `pin_taskbar::a_button_is_owed`); the chrome wears it only when no host does, and takes it
    // back the moment no host owns it because the pin window is reused across pins (a chrome
    // without a button has no way back from the taskbar).
    // Writes are live (`write_the_pin_window_appwindow`); no show/hide is paid here.
    unsafe { pin_real_window::write_the_pin_window_appwindow(pin, !owned) };
    if let Some(host) = film_host() {
        unsafe { pin_real_window::write_the_pin_window_appwindow(host, true) };
    }

    // INVARIANT: both windows are put in `band_place()` here, owned or not: a window given or
    // returned an owner keeps whatever band it wore before (measured), so a band left on the
    // chrome by the previous pin or host would split the pair (`the_pin_window_that_holds_the_band`).
    // WHY not `HWND_NOTOPMOST` for owned pins (old behavior): Windows does not guarantee an owned
    // window stays in its owner's band, so the pin was never topmost while Always On Top was on.
    let band = band_place();
    if let Some(host) = owned.then(film_host).flatten() {
        unsafe { place_pair_in_band_atomic(host, pin, band) };
    } else {
        let _ = unsafe {
            SetWindowPos(
                pin,
                band,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            )
        };
    }
}

/// Whether the tick owes the player's window (or hosted film) the front: a hover-followed film
/// (`current_video_path.is_some()`) or a pinned hosted film (`pinned() &&
/// pin_is_its_own_window() && film_host().is_some()`).
/// WHY the pin arm is asked of the host rather than the hover's bookkeeping: a hover `Hide` can
/// empty that bookkeeping while the pin still owns the window
/// (`pin_lifecycle::a_pin_owns_the_window_a_hide_would_take_down`).
/// Caller: `src/ui/preview_window/event_loop.rs` topmost cadence gate.
pub(super) fn the_video_window_is_owed_the_front(current_video_path: Option<&Path>) -> bool {
    current_video_path.is_some() || (pinned() && pin_is_its_own_window() && film_host().is_some())
}

/// Whether `VIDEO_PID` is the player recorded as begun into this pin's host:
/// `VIDEO_PID != 0 && film_host().is_some() && hosted_player_pid() == Some(VIDEO_PID)`.
/// CONTRACT: pairing only, not that the film is drawing (`the_host_is_drawing`).
/// XREF: replaces finding a top-level player window by pid in settlement/topmost roads
/// (`video_playback.rs::ensure_video_window_topmost`, `ffplay_window.rs`, `pin_playback.rs`,
/// `pin_drag.rs`).
pub(super) fn the_pinned_player_was_begun_in_the_host() -> bool {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    pid != 0 && film_host().is_some() && hosted_player_pid() == Some(pid)
}

/// Heartbeat for repeating an unchanged `the_host_is_drawing` trace line.
/// UNIT: 1 s.
const HOSTED_DRAWING_TRACE_EVERY: Duration = Duration::from_secs(1);

/// Last traced `the_host_is_drawing` answer: `(pid, host HWND as isize [0 = none], drawing, at)`.
type HostedDrawingTrace = (u32, isize, bool, Instant);

/// Log one `the_host_is_drawing` answer when `the_drawing_trace_is_due`; updates
/// `HOST_META.last_hosted_drawing`.
/// WHY dedup: the tick asks several times per pass; logging each wrote megabytes per run. State
/// changes are always logged; an unchanged answer at most once per `HOSTED_DRAWING_TRACE_EVERY`.
fn trace_the_hosted_drawing(pid: u32, host: Option<HWND>, drawing: bool) {
    let Ok(mut meta) = HOST_META.lock() else {
        return;
    };
    let now = Instant::now();
    let host_number = host.map_or(0, |host| host.0 as isize);
    let answer = (pid, host_number, drawing, now);
    if !the_drawing_trace_is_due(meta.last_hosted_drawing, answer, now) {
        return;
    }
    meta.last_hosted_drawing = Some(answer);
    match host {
        Some(host) => note_pin_trace!(
            "hosted drawing pid {pid} host {host:?} drawing {}",
            drawing as u8
        ),
        None => note_pin_trace!("hosted drawing pid {pid} host none false"),
    }
}

/// Whether `answer` is due a line: first answer, a change in `(pid, host, drawing)`, or at least
/// `HOSTED_DRAWING_TRACE_EVERY` since `last` was written.
fn the_drawing_trace_is_due(
    last: Option<HostedDrawingTrace>,
    answer: HostedDrawingTrace,
    now: Instant,
) -> bool {
    last.is_none_or(|(pid, host, drawing, at)| {
        (pid, host, drawing) != (answer.0, answer.1, answer.2)
            || now.duration_since(at) >= HOSTED_DRAWING_TRACE_EVERY
    })
}

/// Whether the pin's host has a picture in it, from either engine/relaunch state: the standing
/// registration in that host (`pin_film_thumbnail::the_standing_source_process`), else
/// `the_hosted_player_is_drawing(VIDEO_PID)`; false with no host.
/// WHY registration, not newest pid: during a relaunch the replacement player is recorded before
/// it has a window, while the previous film is covered and still drawn
/// (`pin_playback::relaunch_pinned_player`); asking the newest pid declared a seek's instant an
/// empty pin.
/// CONTRACT: a painted still cover is not a drawing here — callers combine this with
/// `the_cover_stands()` (`the_band_is_a_standing_host`, `the_picture_stands_to_keep`).
/// Traces every answer (`trace_the_hosted_drawing`).
pub(super) fn the_host_is_drawing() -> bool {
    let Some(host) = film_host() else {
        trace_the_hosted_drawing(0, None, false);
        return false;
    };
    if let Some(standing) = pin_film_thumbnail::the_standing_source_process(host) {
        trace_the_hosted_drawing(standing, Some(host), true);
        return true;
    }
    // No registration yet: the pass between `pin_film_thumbnail::adopt_the_source` and the Shell
    // drawing it; fall back to the host's attached player and its live source (`the_source_is_up`).
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let drawing = the_hosted_player_is_drawing(pid);
    trace_the_hosted_drawing(pid, Some(host), drawing);
    drawing
}

/// Whether a pin waiting for its first hosted film picture has a host that is not on screen yet:
/// `pin_is_its_own_window() && current_media_type() == Some(Video) && the_hover_window_is_up()
/// && film_host().is_some_and(|host| !IsWindowVisible(host)) && !the_cover_stands()`.
/// WHY: the handover keeps the chrome hidden while the hover stays as placeholder until the film
/// draws (`settle_pin_handover`); a pin whose host is already visible (earlier take-up) is not owed.
/// Caller: `pin_lifecycle.rs::show_pinned_window` (hides chrome, `arm_pin_handover`, paints).
pub(super) fn the_pin_is_owed_its_first_picture() -> bool {
    pin_is_its_own_window()
        && current_media_type() == Some(MediaType::Video)
        // The hover must still be the placeholder; with it gone nothing stands in for the pin
        // until its film arrives (`settle_pin_handover`).
        && the_hover_window_is_up()
        // Test host visibility, not "has a picture": a fresh host is created hidden and shown only
        // once a source draws, so a pin shown before that exposes the desktop in its band
        // (`the_host_is_drawing`).
        && film_host().is_some_and(|host| !unsafe { IsWindowVisible(host) }.as_bool())
        && !the_cover_stands()
}

/// Whether the hover preview window (`PREVIEW_HWND`) exists and is visible; the placeholder a pin
/// waiting for its first hosted picture stands behind (`settle_pin_handover`).
fn the_hover_window_is_up() -> bool {
    let preview = PREVIEW_HWND.load(Ordering::SeqCst);
    preview != 0 && unsafe { IsWindowVisible(HWND(preview as *mut _)) }.as_bool()
}

/// Whether `pid` is the player attached to the pin's host and its source is live:
/// `film_host().is_some() && pid != 0 && hosted_player_pid() == Some(pid) &&
/// pin_film_thumbnail::the_source_is_up(pid)`.
/// WHY the pid check: the host outlives players across file steps, so the host alone would report
/// the outgoing source as drawing for the incoming film; the source records the pid it was adopted
/// for. CONTRACT: false while a replacement recorded in the host has no window yet, even if the
/// frozen outgoing picture still draws (`the_host_is_drawing` answers that case).
pub(super) fn the_hosted_player_is_drawing(pid: u32) -> bool {
    film_host().is_some()
        && pid != 0
        && hosted_player_pid() == Some(pid)
        && pin_film_thumbnail::the_source_is_up(pid)
}

/// Whether player `pid` has arrived on screen: a top-level window
/// (`ffplay_window::video_window_for`) or a hosted source drawing into this app's host
/// (`the_hosted_player_is_drawing`).
/// WHY one answer: settlement roads ask one question for both routes; a hosted film publishes no
/// top-level window. XREF: `video_retire.rs::settle_video_retirement`,
/// `pin_swap.rs::PinSwapHold::settle`.
pub(super) fn the_players_window_is_up(pid: u32) -> bool {
    video_window_for(pid).is_some() || the_hosted_player_is_drawing(pid)
}

/// Ensure the pin has its film host placed at the pin's content band, optionally adopting a
/// hover's live host.
/// CONTRACT: `take_down_the_pin_film_host()` and return when the pin has no path or
/// `!the_film_is_shown_in_a_host(&path, None)`; return unchanged when `pinned_content()` is `None`.
/// A live `adopted` host goes to `promote_the_hover_film_host` and returns. Otherwise reuses
/// `film_host()` or creates one, claims ownership (`own_the_pin_window(true)`), moves the host to
/// `the_film_host_box(content)` (no z-order change), re-points the thumbnail
/// (`the_band_was_placed`), places chrome strips, clears stale `VIDEO_HWND` for a hosted player and
/// claims the band.
/// Shows the host (`SW_SHOWNOACTIVATE`) only when `the_hosted_player_is_drawing(VIDEO_PID)`; on a
/// hidden->visible show it first erases black, writes button bits, then calls `the_host_has_appeared`.
/// WHY otherwise hidden: a fresh host is black until its player draws; showing it over the band
/// would blank the hover's film. The tick's
/// `video_playback::ensure_video_window_topmost` shows it once the source draws.
/// WHY pin-derived band: callers (`pin_lifecycle.rs::show_pinned_window`,
/// `pin_playback.rs::adopt_the_hovered_film_in_the_host`) have written pin state before asking.
pub(super) unsafe fn take_up_the_pin_film_host(adopted: Option<HWND>) {
    let Some(path) = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.path.clone())) else {
        take_down_the_pin_film_host();
        return;
    };

    if !the_film_is_shown_in_a_host(&path, None) {
        take_down_the_pin_film_host();
        return;
    }

    let Some(content) = pinned_content() else {
        return;
    };

    if let Some(host) = adopted.filter(|host| unsafe { IsWindow(*host) }.as_bool()) {
        // The hover's host is already the window this road wants: adopt it rather than moving a
        // second host into place; the player keeps drawing into the same source, no frame leaves
        // the screen (`promote_the_hover_film_host`).
        unsafe { promote_the_hover_film_host(host, content) };
        return;
    }

    let host = match film_host() {
        Some(host) => host,
        None => {
            let Some(host) = create() else {
                return;
            };
            note_pin_trace!(
                "host created {:?} pid {} source {:?} client {:?}",
                host,
                VIDEO_PID.load(Ordering::SeqCst),
                pin_film_thumbnail::the_source_window(),
                a_client_box(host),
            );
            host
        }
    };

    // Chrome ownership: the host becomes the pair's Shell window and moves the chrome with it
    // (`own_the_pin_window`); placed before the host is moved to its content box.
    unsafe { own_the_pin_window(true) };

    let (x, y, width, height) = the_film_host_box(content);
    let _ = SetWindowPos(
        host,
        HWND::default(),
        x,
        y,
        width,
        height,
        SWP_NOZORDER | SWP_NOACTIVATE,
    );
    // Re-point the Shell thumbnail/crop to the host's new client box; the source window itself is
    // never asked for a box again — this is a destination rectangle only
    // (`pin_film_thumbnail::the_band_was_placed`).
    pin_film_thumbnail::the_band_was_placed(host);
    pin_chrome_strips::place_the_chrome_strips();

    // INVARIANT: a hosted player publishes no top-level window; clear any stale `VIDEO_HWND` so an
    // older player's handle is not read as this film's picture (`the_players_window_is_up`).
    if the_pinned_player_was_begun_in_the_host() {
        VIDEO_HWND.store(0, Ordering::SeqCst);
    }

    // Show only when the attached player's source is already drawing: a fresh host is black over
    // the band until then, and the band still holds the hover's film (`create`,
    // `set_the_pin_film_host_visible`).
    claim_the_band_for_the_host();
    if the_hosted_player_is_drawing(VIDEO_PID.load(Ordering::SeqCst)) {
        // A host already drawing is shown as an appearance like any other: the first show of a
        // hidden host erases black and re-asks the band (`the_host_has_appeared`).
        let was_up = unsafe { IsWindowVisible(host) }.as_bool();
        if !was_up {
            unsafe { erase_the_host_before_the_show(host) };
        }
        // Button bits for the show; written before `ShowWindow` (live write, no hide/show; see
        // `the_button_follows_the_screen`).
        unsafe { the_button_follows_the_screen(true) };
        let _ = ShowWindow(host, SW_SHOWNOACTIVATE);
        if !was_up {
            unsafe { the_host_has_appeared(host) };
        }
        pin_chrome_strips::sync_the_chrome_strips();
    }
}

/// Promote a hover's running film host into the pin's own: same window, player, source and
/// registration, no frame taken off the screen.
/// WHY possible: a hover host is already a top-level, non-layered `WS_POPUP | WS_CLIPCHILDREN`
/// window showing the film through the Shell thumbnail (`hover_film_host`); only hover-specific
/// bits differ (topmost band, `WS_EX_TRANSPARENT`, `WS_EX_TOOLWINDOW`, `WS_EX_NOACTIVATE`,
/// disabled, no taskbar title/icon, no owner) and are rewritten here.
/// WHY not re-parent: the host must stay a desktop window for the Shell thumbnail; instead the pin
/// chrome becomes the host's owned window (`own_the_pin_window`).
/// CONTRACT: style/owner/band/box change only — no player launch, no freeze, no `time-pos` read.
/// ORDER: foreign player records (`mpv_resident::a_pin_took_it_over`,
/// `audio_guard::a_pin_took_it_over`) -> destroy a different live host -> publish host atomics ->
/// band repaint debt + claim -> taskbar title -> button style words/icon -> strip hover ex bits ->
/// enable -> button bits -> ownership -> placement -> release hover handle -> strips -> trace.
unsafe fn promote_the_hover_film_host(host: HWND, content: ScreenRegion) {
    let pid = hover_film_host::hover_film_host_player().unwrap_or(0);

    // Hover's player is now the pin's resident: drop the hover-resident record so the next hover
    // begins a fresh player once this pin closes (`mpv_resident::a_pin_took_it_over`).
    mpv_resident::a_pin_took_it_over();

    // An audio guard armed for the hover's player switches to the pin road for the same pid: reads
    // already taken stand, pin-only ladder rungs become available (`audio_guard::a_pin_took_it_over`).
    audio_guard::a_pin_took_it_over(pid);

    // A different pin host HWND still live: disown it, unregister its thumbnail and destroy it so
    // promotion never overwrites or leaks it.
    if let Some(previous) = film_host() {
        if previous != host {
            unsafe {
                own_the_pin_window(false);
                pin_film_thumbnail::forget_the_thumbnail_of(previous);
                destroy_raw_host(previous);
            }
        }
    }

    // Publish the pin's host atomics before any road that asks host questions under the pin lock
    // runs: the hover's player is the pin's, its frame already drawing (proved by the hover). The
    // `the_band_owes_a_repaint` below repays the pre-promotion paint of a pin with no host yet
    // (`the_band_is_a_standing_host`).
    HOST_ATOMICS.host.store(host.0 as isize, Ordering::SeqCst);
    HOST_ATOMICS.player.store(pid, Ordering::SeqCst);
    HOST_ATOMICS.presented_pid.store(pid, Ordering::SeqCst);
    VIDEO_HWND.store(0, Ordering::SeqCst);
    the_band_owes_a_repaint();
    // Window is the pin's band from here, picture included (`the_band_is_a_standing_host`).
    claim_the_band_for_the_host();
    // Host carries the pin's taskbar title (`pin_taskbar::set_pin_taskbar_title`).
    unsafe { pin_taskbar::set_pin_taskbar_title(host) };

    // Give the promoted host the pair's button style words and app icon: it came from the hover's
    // class and never went through `create_raw_host` (`the_button_shells_reads_its_gestures_from`).
    unsafe { the_button_shells_reads_its_gestures_from(host) };

    // Clear the hover-only ex bits (`WS_EX_TRANSPARENT`, `WS_EX_TOOLWINDOW`, `WS_EX_NOACTIVATE`)
    // and `WS_EX_APPWINDOW`: a Shell-listed pin host wears none (see `create_raw_host`).
    // GOTCHA: the app-window bit is rewritten live below by `the_button_follows_the_screen`
    // (`pin_real_window::write_the_pin_window_appwindow`); never hide/re-show a window for it.
    let ex = unsafe { GetWindowLongPtrW(host, GWL_EXSTYLE) };
    let ex = ex
        & !(WS_EX_TRANSPARENT.0 as isize)
        & !(WS_EX_TOOLWINDOW.0 as isize)
        & !(WS_EX_NOACTIVATE.0 as isize)
        & !(WS_EX_APPWINDOW.0 as isize);
    let _ = unsafe { SetWindowLongPtrW(host, GWL_EXSTYLE, ex) };
    // Flush style bits without touching z-order: host stays where it is until ownership and
    // `place_the_pin_in_the_band` move host + chrome atomically into the target band.
    let _ = unsafe {
        SetWindowPos(
            host,
            HWND::default(),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOZORDER | SWP_FRAMECHANGED,
        )
    };
    // The hover host was created disabled; a pin host must be an ordinary enabled window (the
    // Shell activates/minimizes it and it carries the pair's button). Presses stay off it through
    // `answer_a_host`'s `WM_NCHITTEST` -> `HTTRANSPARENT`.
    let _ = unsafe { EnableWindow(host, true) };
    // Pair's button bits from here: host true, chrome false (host is the listed window).
    unsafe { the_button_follows_the_screen(true) };

    // Chrome becomes the host's owned window; place the host at the pin's box and move the pair
    // into the setting's band in one transaction. The host keeps the picture (was the hover's
    // window on screen, now the pin's, moved to the band the pin was painted around).
    unsafe { own_the_pin_window(true) };
    unsafe { place_the_pin_film_host(content) };
    let pin = pin_real_window::real_pin_window().unwrap_or(host);
    unsafe { place_the_pin_in_the_band(pin, band_place()) };

    // Release the hover module's handle so its teardown cannot destroy the pin's host, then raise
    // the chrome strips over the window that is the film's now.
    hover_film_host::forget_the_hover_film_host_that_was_handed_over(host);
    unsafe { pin_chrome_strips::raise_the_chrome_strips_over_the_host() };

    note_pin_trace!(
        "host promoted {:?} pid {} source {:?} client {:?} band {:?}",
        host,
        pid,
        pin_film_thumbnail::the_source_window(),
        a_client_box(host),
        band_place(),
    );
}

/// Move the film host to the box of `content` without showing it or changing z-order; no-op when
/// there is no host.
/// CONTRACT: skips `SetWindowPos` when the host rect already equals the box; a same-size move
/// omits `SWP_NOCOPYBITS` (keeps a live video client surface), a resize passes it; then re-points
/// the thumbnail (`the_band_was_placed`), records the resize probe and places the chrome strips.
/// Callers: `pin_lifecycle.rs::ensure_pinned_sibling_box`, `sync_film_host_from_pin`,
/// `promote_the_hover_film_host`.
pub(super) unsafe fn place_the_pin_film_host(content: ScreenRegion) {
    let Some(host) = film_host() else {
        return;
    };

    let (x, y, width, height) = the_film_host_box(content);
    let mut current = RECT::default();
    let cur = unsafe { GetWindowRect(host, &mut current) }
        .is_ok()
        .then_some((current.left, current.top, current.right, current.bottom));
    let started = pin_resize_probe::a_step_started();
    // Skip SetWindowPos when already at the exact rect; a move-only step omits `SWP_NOCOPYBITS` so
    // a hover->pin move never wipes a live host's client surface (a resize discards it instead).
    if cur != Some((x, y, x + width, y + height)) {
        let same_size = cur.is_some_and(|r| r.2 - r.0 == width && r.3 - r.1 == height);
        let flags = if same_size {
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOSIZE
        } else {
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOCOPYBITS
        };
        let _ = SetWindowPos(host, HWND::default(), x, y, width, height, flags);
    }
    // A resize step costs this one call on the thumbnail road: the destination is the host's new
    // client area. `the_band_was_placed` -> `settle_the_registration` can slide the source
    // (`move_the_source`) and read `osd-dimensions` synchronously; the source is never resized
    // (`pin_film_thumbnail`).
    pin_film_thumbnail::the_band_was_placed(host);
    pin_resize_probe::note_the_host_placement(started);
    pin_chrome_strips::place_the_chrome_strips();
}

/// Sync the pin chrome window's geometry and DPI to the film host's current window rect.
/// Callers: `answer_a_host` on `WM_WINDOWPOSCHANGED` (host) and on `WM_DPICHANGED` after applying
/// the suggested rect.
/// CONTRACT: no-op while `syncing_pair` is already set (re-entrancy guard shared with
/// `sync_film_host_from_pin`; `ResetGuard` clears it on every exit), when the host is invalid or
/// iconic, when `GetWindowRect` fails, when there is no pin, or when content and dpi are unchanged.
/// Else stores `content`/`dpi` on the pin, moves the pin to `pin.window_box()`, places chrome
/// strips, repaints the pin (`paint::render_layered_preview`) and re-points the thumbnail
/// (`the_band_was_placed`).
/// GOTCHA: the `syncing_pair` flag breaks the `WM_WINDOWPOSCHANGED` echo between host and pin.
pub(super) unsafe fn sync_pin_with_film_host_position(host: HWND) {
    if HOST_ATOMICS.syncing_pair.swap(true, Ordering::SeqCst) {
        return;
    }
    struct ResetGuard;
    impl Drop for ResetGuard {
        fn drop(&mut self) {
            HOST_ATOMICS.syncing_pair.store(false, Ordering::SeqCst);
        }
    }
    let _guard = ResetGuard;

    if !unsafe { IsWindow(host) }.as_bool() || unsafe { IsIconic(host) }.as_bool() {
        return;
    }

    let mut rect = RECT::default();
    if unsafe { GetWindowRect(host, &mut rect) }.is_err() {
        return;
    }

    let content: ScreenRegion = (rect.left, rect.top, rect.right, rect.bottom);
    let dpi = displays::dpi_at(rect.left, rect.top);

    let pin_box = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if pin.content == content && pin.dpi == dpi {
            return;
        }
        pin.content = content;
        pin.dpi = dpi;
        pin.window_box()
    };

    let pin = pinned_window();
    if !pin.is_invalid() && unsafe { IsWindow(pin) }.as_bool() {
        let _ = unsafe {
            SetWindowPos(
                pin,
                HWND::default(),
                pin_box.0,
                pin_box.1,
                (pin_box.2 - pin_box.0).max(1),
                (pin_box.3 - pin_box.1).max(1),
                SWP_NOZORDER | SWP_NOACTIVATE,
            )
        };
    }

    pin_chrome_strips::place_the_chrome_strips();
    if !pin.is_invalid() {
        unsafe { paint::render_layered_preview(pin) };
    }
    pin_film_thumbnail::the_band_was_placed(host);
}

/// Re-place the film host to match `pinned_content()` after the pin window moved (WM_MOVE /
/// WM_WINDOWPOSCHANGED / display change).
///
/// CONTRACT: no-op when no host, host invalid or `IsIconic`, pin absent/collapsed (`pinned_content`
/// returns None), or host rect already equals the pin content box; else `place_the_pin_film_host`.
/// GOTCHA: `_pin` is unused (box comes from `pinned_content`); `syncing_pair` is shared with
/// `sync_pin_with_film_host_position` and reset by `ResetGuard` on every exit, breaking the
/// WM_WINDOWPOSCHANGED echo loop between host and pin placements.
pub(super) unsafe fn sync_film_host_from_pin(_pin: HWND) {
    if HOST_ATOMICS.syncing_pair.swap(true, Ordering::SeqCst) {
        return;
    }
    struct ResetGuard;
    impl Drop for ResetGuard {
        fn drop(&mut self) {
            HOST_ATOMICS.syncing_pair.store(false, Ordering::SeqCst);
        }
    }
    let _guard = ResetGuard;

    let Some(host) = film_host() else {
        return;
    };
    if !unsafe { IsWindow(host) }.as_bool() || unsafe { IsIconic(host) }.as_bool() {
        return;
    }

    let Some(content) = pinned_content() else {
        return;
    };

    let mut rect = RECT::default();
    if unsafe { GetWindowRect(host, &mut rect) }.is_ok() {
        let host_content = (rect.left, rect.top, rect.right, rect.bottom);
        if host_content == content {
            return;
        }
    }

    unsafe { place_the_pin_film_host(content) };
}

/// Re-ask the pair's band once the film host has just appeared (`take_up_the_pin_film_host`,
/// `set_the_pin_film_host_visible`).
///
/// INVARIANT (WHY): band placements made while the host is hidden (`show_pinned_window`,
/// `take_up_the_pin_film_host`, `take_the_band_and_give_it_back`) do not raise the pair. With
/// `Pin Mode → Always On Top` off the pair otherwise comes up behind the window in front of the
/// listing. Measured: `HWND_NOTOPMOST` on an ordinary window and showing a hidden window are both
/// no-ops for z-order; the raise takes `HWND_TOPMOST` for one call then re-asks `band_place()`.
/// GOTCHA: `HWND_TOP` is never used for a raise in this module (refused without foreground).
/// CONTRACT: does not clear `PIN_BAND_HELD` / `PIN_STEP_BAND_HELD`; when `band_place()` returns
/// `HWND_TOPMOST` (held or setting) topmost is placed once, not flipped.
unsafe fn the_host_has_appeared(host: HWND) {
    let pin = pinned_window();
    let band = band_place();
    if band != HWND_TOPMOST {
        note_pin_trace!(
            "host appeared {:?}: the band taken to bring the pair forward",
            host
        );
        unsafe { place_the_pin_in_the_band(pin, HWND_TOPMOST) };
    }
    unsafe { place_the_pin_in_the_band(pin, band) };
}

/// True when `(host, visible)` differs from the last traced show (`HOST_META.last_host_show`):
/// dedups the per-tick `host visible` trace line written by `trace_the_host_show`.
fn the_show_is_new(last: Option<(isize, bool)>, host: isize, visible: bool) -> bool {
    last != Some((host, visible))
}

/// Write one `host visible` trace line only when `the_show_is_new`; updates `last_host_show` and
/// samples `what_is_above(host)` + foreground window description for skew diagnostics.
fn trace_the_host_show(host: HWND, visible: bool) {
    let Ok(mut meta) = HOST_META.lock() else {
        return;
    };
    if !the_show_is_new(meta.last_host_show, host.0 as isize, visible) {
        return;
    }
    meta.last_host_show = Some((host.0 as isize, visible));
    // Payload: what sits above the host and the foreground window when the show was asked — covers
    // `host came up over the user's work` and `shown while another app had focus`.
    note_pin_trace!(
        "host visible {} {:?} above={} foreground={}",
        visible as u8,
        host,
        what_is_above(host),
        // SAFETY: GetForegroundWindow has no preconditions; null is described as "none".
        a_window_description(unsafe { GetForegroundWindow() })
    );
}

/// Test-only count of `set_the_pin_film_host_visible(false)` calls this run (incremented before the
/// `film_host()` check, so host-less calls count too).
#[cfg(test)]
pub(super) fn host_hides_asked() -> u32 {
    HOST_ATOMICS.host_hides_asked.load(Ordering::SeqCst)
}

/// Show or hide the film host and propagate visibility to its thumbnail source and chrome strips.
///
/// Hide callers: `take_the_film_off_the_band` (film leaving the pin; registration dropped first) and
/// `hide_pinned_siblings` (`src/ui/preview_window/pin_bubble.rs`; pin put away as a window, pin
/// collapsed so the diagnostic is skipped); `film_surface::Win32FilmSurface::sync_chrome` forwards
/// `visible`. Show callers: `bring_the_film_back`, `video_playback::ensure_video_window_topmost`,
/// `pin_drag::set_pinned_player_window_visible`.
/// GOTCHA: a show request returns early while the host is `IsIconic` — showing a minimized window
/// would restore it every tick and undo the user's minimize; `bring_the_film_back` clears `IsIconic`
/// first. The early return skips the trace/source/strip sync below.
/// GOTCHA: hiding while `pinned() && !pin_is_collapsed()` with a standing thumbnail source
/// (`pin_film_thumbnail::the_source_is_standing`) logs a diagnostic because a hidden host under a
/// live pin is a blank band; expected hides either collapse the pin or drop the registration first.
/// ORDER (hidden->visible): erase host client black (`erase_the_host_before_the_show`), write the
/// button bits (`the_button_follows_the_screen(true)`), `ShowWindow(SW_SHOWNOACTIVATE)`, trace,
/// `claim_the_band_for_the_host`, `the_host_has_appeared`, `set_the_source_visible(true)`,
/// `the_band_owes_a_repaint`. (visible->hidden): `ShowWindow(SW_HIDE)`, trace,
/// `the_button_follows_the_screen(false)`, `set_the_source_visible(false)`. Always ends with
/// `pin_chrome_strips::sync_the_chrome_strips` (strips are the pin window's children, not the host's).
pub(super) unsafe fn set_the_pin_film_host_visible(visible: bool) {
    #[cfg(test)]
    if !visible {
        HOST_ATOMICS.host_hides_asked.fetch_add(1, Ordering::SeqCst);
    }
    if let Some(host) = film_host() {
        // `was_up` gates the one-time hidden->visible work below (pre-show erase, `the_host_has_appeared`,
        // repaint debt, button write). `the_band_is_a_standing_host` treats a hidden host as black claim.
        let was_up = unsafe { IsWindowVisible(host) }.as_bool();
        // GOTCHA: never show a host the Shell has minimized (`IsIconic`): ShowWindow restores it, so a
        // tick asking to show it would undo the user's minimize every pass; the Shell owns restoring via
        // the host's taskbar button. Returns early, skipping trace/source/strip work below.
        if visible && unsafe { IsIconic(host) }.as_bool() {
            return;
        }
        // GOTCHA: hiding while a pin is live, uncollapsed, with a standing thumbnail source is a blank
        // band; record it as a defect. Expected hides collapse the pin first (`hide_pinned_siblings`) or
        // forget the registration first (`take_the_film_off_the_band`).
        if !visible
            && pinned()
            && !pin_is_collapsed()
            && pin_film_thumbnail::the_source_is_standing(hosted_player_pid().unwrap_or(0))
        {
            note_pin_trace!(
                "film host hidden while a pin lives {:?}: the picture was the standing source",
                host,
            );
        }
        if visible {
            // ORDER: write the black before the first show; a never-painted host composes as the desktop seen
            // through the pin's band (`erase_the_host_before_the_show`).
            if !was_up {
                unsafe { erase_the_host_before_the_show(host) };
            }
            // ORDER: set the pair's WS_EX_APPWINDOW bits before the show so the Shell reads the host as the
            // button's window on that show (`the_button_follows_the_screen`, `write_the_pin_window_appwindow`).
            unsafe { the_button_follows_the_screen(true) };
        }
        let _ = ShowWindow(host, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE });
        // Trace after ShowWindow so the line reflects the desktop after the show was asked.
        trace_the_host_show(host, visible);
        if visible {
            claim_the_band_for_the_host();
            // ORDER: on hidden->visible, re-ask the band now that the host is visible (`the_host_has_appeared`);
            // band writes while hidden did not raise the pair.
            if !was_up {
                unsafe { the_host_has_appeared(host) };
            }
        } else {
            // Hidden host hands the pair's taskbar button back to the pin chrome (`the_button_follows_the_screen(false)`).
            unsafe { the_button_follows_the_screen(false) };
        }
        // Source visibility follows the host (the Shell draws no thumbnail of a hidden window);
        // `take_down_the_pin_film_host` also hides the source directly.
        pin_film_thumbnail::set_the_source_visible(visible);
        // hidden->visible owes one band repaint: the pin's band has not painted this host yet.
        if visible && !was_up {
            the_band_owes_a_repaint();
        }
    }
    // Strips are the pin window's children; sync them on every exit so chrome matches host visibility.
    pin_chrome_strips::sync_the_chrome_strips();
}

/// Take the film off the pin's band before the pin shows no film or another one.
///
/// ORDER (load-bearing): `forget_the_thumbnail_because` (drop DWM registration) -> `put_the_cover_away`
/// -> hide host (`set_the_pin_film_host_visible(false)`) -> `release_the_band` -> terminate hosted
/// player + clear host player state -> `the_band_owes_a_repaint`. Hiding with the source still
/// registered is the blank frame this road avoids; leaving the band claimed makes
/// `the_band_is_a_standing_host` paint an opaque black rectangle where the film was.
pub(super) unsafe fn take_the_film_off_the_band() {
    pin_film_thumbnail::forget_the_thumbnail_because("the film is leaving the pin");
    // Cover belongs to this film; the host may show another next (`put_the_cover_away`).
    put_the_cover_away();
    unsafe { set_the_pin_film_host_visible(false) };
    // INVARIANT: release the band claim once registration and cover are gone; otherwise
    // `the_band_is_a_standing_host` keeps claiming the pixel as black.
    release_the_band();
    // End the hosted player (`terminate_player_pid` is a non-blocking kill request). Only once
    // `!is_player_pid_alive(pid)` drop the engine record and video-process state; host atomics and
    // `player_file` are cleared regardless.
    if let Some(pid) = hosted_player_pid() {
        terminate_player_pid(pid);
        if !ffplay_window::is_player_pid_alive(pid) {
            engine_processes::forget(pid);
            ffplay_window::clear_video_process_state(pid);
        }
        HOST_ATOMICS.player.store(0, Ordering::SeqCst);
        HOST_ATOMICS.presented_pid.store(0, Ordering::SeqCst);
        if let Ok(mut meta) = HOST_META.lock() {
            meta.player_file = None;
        }
    }
    the_band_owes_a_repaint();
}

/// Capture a taskbar still for `host`, invalidate the Shell's iconic bitmaps
/// (`pin_taskbar_mirror::the_stills_are_out_of_date`), and force the Shell to use the app's bitmap
/// (`pin_taskbar::the_buttons_still_is_the_apps_own(host, true)`).
///
/// WHY: a film host's own rows are the black erase; the film is a DWM thumbnail composed over the
/// client, so the Shell freezing the host's composition would show black. `take_the_picture_of` ->
/// `capture_window_pixels` captures the thumbnail source window via `PrintWindow` (fallback: host,
/// then in-memory media; all-black frames rejected; desktop DC never read) into `PIN_PICTURE`.
/// Forcing the still keeps the hover of a minimized host the pin instead of the fallback icon.
/// ORDER: callers take the picture while the host is still visible (`put_the_pins_window_in_the_taskbar`
/// / collapse). The bubble->taskbar row runs after collapse, where `take_the_pins_picture` no-ops on
/// the down window and the collapse still is reused, but the force flag is still written here.
/// SAFETY: `host` is a window of this app's carrying the pin's button (film host, or the real pin
/// window on the own-window bubble path) that supplies its own stills.
pub(super) unsafe fn keep_the_pins_picture_for_the_taskbar(host: HWND) {
    unsafe { take_the_pins_picture(host) };
    pin_taskbar_mirror::the_stills_are_out_of_date(host);
    unsafe { pin_taskbar::the_buttons_still_is_the_apps_own(host, true) };
}

/// Capture window pixels into `PIN_PICTURE` through `pin_taskbar_mirror::take_the_picture_of`.
///
/// CONTRACT: no-op when `the_pin_window_is_down(host)` (hidden or iconic), keeping the previously
/// stored still (e.g. taken at collapse). Called on every collapse, not only taskbar target: a pin
/// moved bubble->taskbar later uses this frame on the host's button.
/// SAFETY: `host` is this app's film host or real pin window, asked before it leaves the screen.
pub(super) unsafe fn take_the_pins_picture(host: HWND) {
    if the_pin_window_is_down(host) {
        return;
    }

    pin_taskbar_mirror::take_the_picture_of(host);
}

/// Show the film pair again on pin restore: un-iconic the host if needed, then
/// `set_the_pin_film_host_visible(true)` (host + source visible, strips synced), drop the forced
/// still (`the_buttons_still_is_the_apps_own(host, false)`), forget `PIN_PICTURE`.
///
/// WHY: collapse/put-away hides the host and `the_pin_owes_a_show` returns false for a chrome-owned
/// pin, so no tick shows it back. Called from `pin_lifecycle.rs::restore_the_pin_from_the_tray` and
/// the bubble restore path so the film returns in the restore's own pass.
/// SAFETY: film host handle is this app's own window; called during restore with the pin up.
pub(super) unsafe fn bring_the_film_back() {
    let Some(host) = film_host() else {
        return;
    };

    // GOTCHA: the Shell can deliver SIZE_RESTORED before IsIconic clears; `set_the_pin_film_host_visible`
    // early-returns on an iconic host (tick gate). Un-iconic here without activation (the restore gave
    // the foreground to the pin's own window).
    if unsafe { IsIconic(host) }.as_bool() {
        let _ = unsafe { ShowWindow(host, SW_SHOWNOACTIVATE) };
    }

    unsafe { set_the_pin_film_host_visible(true) };

    // Pin is live again: drop the forced still and stored PIN_PICTURE so a hover is not frozen.
    unsafe { pin_taskbar::the_buttons_still_is_the_apps_own(host, false) };
    pin_taskbar_mirror::forget_the_pin_picture();
}

/// Tear down the film host and its state: release step-band hold, hide/unregister thumbnail source
/// and write held-frame summary, clear band claim/cover/still, disown pin chrome, terminate hosted
/// player, destroy host HWND, clear host/player/presented atomics and `player_file`/`last_host_show`.
/// Strips are the pin window's children and stay; next take-up re-places them (`pin_chrome_strips`).
pub(super) unsafe fn take_down_the_pin_film_host() {
    // ORDER: give the step band back before destroying the host that owns it; a stale PIN_STEP_BAND_HELD
    // would make later placements answer topmost (`pin_lifecycle::give_the_step_band_back`).
    unsafe { pin_lifecycle::give_the_step_band_back() };
    // ORDER: hide the thumbnail source and drop its DWM registration before the host window goes
    // (registration on a destroyed host leaks Shell resources); the held-frames summary is written
    // first, before `forget_the_thumbnail_because` resets the record.
    pin_film_thumbnail::set_the_source_visible(false);
    // Final settle of counted held frames for the pin's life (summary line written, counters zeroed).
    pin_film_thumbnail::settle_the_held_frames();
    pin_film_thumbnail::forget_the_thumbnail_because("the pin is ending");
    // No host any more: release the band claim (`the_band_is_a_standing_host`).
    release_the_band();
    // Cover went with the picture; no host left to re-crop it into (`put_the_cover_away`).
    put_the_cover_away();
    // Drop the stored taskbar still (PIN_PICTURE) with the window it pictured.
    pin_taskbar_mirror::forget_the_pin_picture();
    // ORDER: disown the pin chrome (GWLP_HWNDPARENT -> NULL) before DestroyWindow(host): Win32 destroys
    // owned windows with the owner and the pin window is reused across pins (`own_the_pin_window`).
    unsafe { own_the_pin_window(false) };
    // ORDER: terminate the hosted player before destroying its host window. `terminate_player_pid` is a
    // non-blocking kill request; if the player is still alive its `engine_processes` record stays for
    // next-run `reap_leftovers` (no in-loop orphan retry on this path).
    if let Some(pid) = hosted_player_pid() {
        terminate_player_pid(pid);
        // Drop the engine_processes record only once the player is confirmed gone (`is_player_pid_alive`).
        if !ffplay_window::is_player_pid_alive(pid) {
            engine_processes::forget(pid);
        }
    }
    if let Some(host) = film_host() {
        destroy_raw_host(host);
    }
    HOST_ATOMICS.host.store(0, Ordering::SeqCst);
    HOST_ATOMICS.player.store(0, Ordering::SeqCst);
    HOST_ATOMICS.presented_pid.store(0, Ordering::SeqCst);
    if let Ok(mut meta) = HOST_META.lock() {
        meta.player_file = None;
        meta.last_host_show = None;
    }
}

/// Destroy a film host HWND; logs and returns false on `DestroyWindow` failure.
/// SAFETY: `host` is a live HWND created on this thread (DestroyWindow fails across threads).
pub(super) unsafe fn destroy_raw_host(host: HWND) -> bool {
    match DestroyWindow(host) {
        Ok(()) => true,
        Err(err) => {
            note_pin_trace!("pin film host DestroyWindow failed {:?}: {err:?}", host);
            false
        }
    }
}

/// Seam bridge for `film_surface::Win32FilmSurface::sync_chrome` -> `own_the_pin_window(owned)`;
/// dead_code (the Win32 surface adapter has no production caller).
#[allow(dead_code)]
pub(super) unsafe fn sync_chrome_ownership(owned: bool) {
    own_the_pin_window(owned);
}

/// Create the hidden film-host HWND: class `FILM_HOST_CLASS` (registered once per run with the app
/// icon and NULL_BRUSH background; WM_ERASEBKGND painted in `answer_a_host`), 1x1 at (0,0),
/// `WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN`, `WS_EX_APPWINDOW`.
/// INVARIANT: `WS_EX_APPWINDOW` is always set regardless of `Pin Mode → Always On Top`; the host
/// carries the pair's taskbar button (`the_button_follows_the_screen`). Finishes with
/// `the_button_shells_reads_its_gestures_from(host)`.
/// Callers: `create()` and `film_surface::Win32FilmSurface::create_host`.
pub(super) unsafe fn create_raw_host() -> Option<HWND> {
    FILM_HOST_CLASS_REGISTERED.call_once(|| {
        let hinstance = GetModuleHandleW(None).expect("the module's own handle");
        let icon = unsafe { crate::app::app_icon::app_icon() };
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(the_default_answer),
            hInstance: hinstance.into(),
            hIcon: icon,
            hIconSm: icon,
            hbrBackground: HBRUSH(GetStockObject(NULL_BRUSH).0),
            lpszClassName: FILM_HOST_CLASS,
            ..Default::default()
        };
        RegisterClassExW(&class);
    });

    let hinstance = GetModuleHandleW(None).ok()?;
    let host = CreateWindowExW(
        WS_EX_APPWINDOW,
        FILM_HOST_CLASS,
        w!("film host"),
        WS_POPUP | WS_SYSMENU | WS_MINIMIZEBOX | WS_CLIPCHILDREN,
        0,
        0,
        1,
        1,
        HWND::default(),
        None,
        hinstance,
        None,
    )
    .ok()?;
    unsafe { the_button_shells_reads_its_gestures_from(host) };
    Some(host)
}

/// The film's source window (`pin_film_thumbnail::the_source_window`) when a film host exists, else
/// `None` (caller `event_loop.rs` falls back to `VIDEO_HWND`). Published as `PIN_KEYS_VIDEO` so
/// `key_input::pin_owns_caret` / `pin_owns_foreground` treat the player's window as the pin's.
/// CONTRACT: `None` when no host or no adopted source; does not check `the_source_is_up`.
pub(super) fn the_films_own_window() -> Option<HWND> {
    film_host()
        .is_some()
        .then(pin_film_thumbnail::the_source_window)
        .flatten()
}

/// `GetClientRect` size `(width, height)` for trace lines; `None` when the call fails (window gone).
fn a_client_box(hwnd: HWND) -> Option<(i32, i32)> {
    let mut rect = RECT::default();
    (unsafe { GetClientRect(hwnd, &mut rect) }.is_ok()).then_some((rect.right, rect.bottom))
}

unsafe fn create() -> Option<HWND> {
    let host = create_raw_host()?;

    // GOTCHA: host is an ordinary enabled window (no WS_DISABLED); presses are kept off it by
    // `answer_a_host`'s WM_NCHITTEST -> HTTRANSPARENT. Disabling it made button clicks deliver nothing
    // and stopped the Shell activating/minimizing the pair's taskbar-button window.
    HOST_ATOMICS.host.store(host.0 as isize, Ordering::SeqCst);
    // Trace origin line: appwindow bit (WS_EX_APPWINDOW), pin_always_on_top(), host owner (none yet),
    // pin owner (written later by `own_the_pin_window`).
    note_pin_trace!(
        "film host created appwindow={} always-on-top={} owner={} pin-owner={}",
        ((GetWindowLongPtrW(host, GWL_EXSTYLE) as u32 & WS_EX_APPWINDOW.0) != 0) as u8,
        pin_lifecycle::pin_always_on_top() as u8,
        window_name(HWND(GetWindowLongPtrW(host, GWLP_HWNDPARENT) as *mut _)),
        window_name(HWND(
            GetWindowLongPtrW(pinned_window(), GWLP_HWNDPARENT) as *mut _
        )),
    );
    // The host is the Shell-listed window: give it the pin's taskbar title (`set_pin_taskbar_title`) and
    // opt into supplying its own iconic still (`supply_the_stills_of_this_window`), because its own rows
    // are black, not the DWM-composed film (`keep_the_pins_picture_for_the_taskbar`).
    unsafe { pin_taskbar::set_pin_taskbar_title(host) };
    unsafe { pin_taskbar::supply_the_stills_of_this_window(host) };
    // ORDER: creating the host put it above the pin-window child strips; raise the strips back over it
    // (`raise_the_chrome_strips_over_the_host`).
    unsafe { pin_chrome_strips::raise_the_chrome_strips_over_the_host() };
    Some(host)
}

/// Give `host` the pair's taskbar-button style words (`WS_SYSMENU | WS_MINIMIZEBOX`) and the app icon
/// for both `WM_SETICON` sizes.
///
/// WHY words: a window with no system menu gets a taskbar button with no icon, and the button's own
/// menu supplies minimize/restore; same pair as `pin_taskbar::stand_in_style` and
/// `pin_real_window::real_pin_style`. This host has no WS_CAPTION so the menu is never drawn.
/// WHY icon: a class without an icon (the hover class a promoted host came from) draws the default
/// exe rectangle; setting an already-set icon is a no-op, so this is safe on fresh and promoted hosts.
/// ORDER: after changing `GWL_STYLE`, call `SetWindowPos(... SWP_FRAMECHANGED)` so the window re-reads
/// its style (same rule as `pin_real_window::ask_the_window_to_re_read_its_style` for ex-style).
/// `the_button_follows_the_screen` writes the pair's `WS_EX_APPWINDOW` bits via
/// `pin_real_window::write_the_pin_window_appwindow` (which also syncs ITaskbarList AddTab/DeleteTab
/// when the window is visible).
unsafe fn the_button_shells_reads_its_gestures_from(host: HWND) {
    let style = unsafe { GetWindowLongPtrW(host, GWL_STYLE) };
    let wanted = style | (WS_SYSMENU | WS_MINIMIZEBOX).0 as isize;
    if wanted != style {
        let _ = unsafe { SetWindowLongPtrW(host, GWL_STYLE, wanted) };
        let _ = unsafe {
            SetWindowPos(
                host,
                None,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            )
        };
    }

    // Both sizes: ICON_SMALL feeds the title bar/taskbar button; ICON_BIG feeds Alt+Tab/window lists.
    let icon = unsafe { crate::app::app_icon::app_icon() };
    let icon = LPARAM(icon.0 as isize);
    let _ = unsafe { SendMessageW(host, WM_SETICON, WPARAM(ICON_BIG as usize), icon) };
    let _ = unsafe { SendMessageW(host, WM_SETICON, WPARAM(ICON_SMALL as usize), icon) };
}

/// Hover player frozen by a hover->pin take-up, and the frame second the pin's hosted player was
/// started on (`pin_playback.rs::relaunch_pinned_player` -> `hold_the_hover_for_the_handover`).
/// INVARIANT: `pid` is the replaced hover mpv player, detached from `CURRENT_MEDIA` and held paused
/// on `seconds` (`freeze_the_outgoing_picture`); `settle_pin_handover` retires it on every terminal path.
#[derive(Clone, Copy)]
struct FrozenHover {
    /// Outgoing hover player pid, still holding its last frame on screen.
    pid: u32,
    /// UNIT: seconds. Hover frame position; also the `--start` second for the pin's hosted player and the
    /// comparison point in `the_hosted_frame_is_presented`.
    seconds: f64,
}

/// Record the frozen hover `(pid, seconds)` for the pending handover (overwrites any previous;
/// stored in `HOST_META.pin_handover_hover`).
pub(super) fn hold_the_hover_for_the_handover(pid: u32, seconds: f64) {
    if let Ok(mut meta) = HOST_META.lock() {
        meta.pin_handover_hover = Some(FrozenHover { pid, seconds });
    }
}

/// The frozen hover recorded for the current handover, if any.
fn held_hover() -> Option<FrozenHover> {
    HOST_META
        .lock()
        .ok()
        .and_then(|meta| meta.pin_handover_hover)
}

/// Test accessor: `(pid, seconds)` of the held hover (see `FrozenHover`).
#[cfg(test)]
pub(super) fn held_hover_for_a_test() -> Option<(u32, f64)> {
    held_hover().map(|frozen| (frozen.pid, frozen.seconds))
}

/// Retire the frozen hover: destroy the hover film host if it still holds `pid`
/// (`hover_film_host::take_down_the_hover_film_host_if_it_held`; the player's own window outlives the
/// host, so that call does not kill it), then `retire_orphaned_player(pid)` (kill request; an
/// unconfirmed kill is parked in ORPHANED_VIDEO_KILLS for the loop's retry).
fn retire_the_frozen_hover(frozen: Option<FrozenHover>) {
    if let Some(frozen) = frozen {
        // Destroy the hover film host only if it still owns this player (owner-aware). Host teardown does not
        // kill the player process, so `retire_orphaned_player` below ends it or parks it for the loop's retry.
        unsafe { hover_film_host::take_down_the_hover_film_host_if_it_held(frozen.pid) };
        retire_orphaned_player(frozen.pid);
    }
}

/// CONTRACT: true while a handover is armed (`HOST_META.pin_handover_since` is Some), the
/// `VIDEO_START_WAIT_SECS` bound has not elapsed, and the pin's own window is not visible. Does not
/// check hover visibility or chrome state.
///
/// Readers: `pin_lifecycle.rs::the_pin_owes_a_show` (leave a waiting pin down),
/// `pin_chrome_layout.rs::pin_is_playing_current` (hold the film), and `pin_chrome_is_held_down` /
/// `refresh_pin_chrome` (hold strips down). Because visibility and the timeout end this answer
/// logically, a road that forgets `disarm_pin_handover` still cannot hold chrome, pause, or hide the
/// pin past the handover's own end.
/// SEE: `the_handover_has_run_out` (`>= VIDEO_START_WAIT_SECS`, 10 s).
pub(super) fn pin_handover_armed() -> bool {
    let Some(since) = HOST_META
        .lock()
        .ok()
        .and_then(|meta| meta.pin_handover_since)
    else {
        return false;
    };

    !the_handover_has_run_out(since) && !the_pins_own_window_is_on_the_screen()
}

/// True once `since` has reached `VIDEO_START_WAIT_SECS` (10 s, inclusive).
fn the_handover_has_run_out(since: Instant) -> bool {
    since.elapsed() >= Duration::from_secs(VIDEO_START_WAIT_SECS)
}

/// True when the pin's own window exists and `IsWindowVisible` — the event that ends a handover wait
/// (`show_pinned_window` shows it). A pin standing in the preview window has no own window, and a
/// film is only taken up in one of its own (`pin_lifecycle.rs::pin_should_stand_in_its_own_window`).
fn the_pins_own_window_is_on_the_screen() -> bool {
    pin_real_window::real_pin_window().is_some_and(|pin| unsafe { IsWindowVisible(pin) }.as_bool())
}

/// Start the handover wait (`pin_handover_since = Some(now)`); called from
/// `pin_lifecycle.rs::show_pinned_window` after starting the hosted player behind the hover.
pub(super) fn arm_pin_handover() {
    if let Ok(mut meta) = HOST_META.lock() {
        meta.pin_handover_since = Some(Instant::now());
    }
}

/// Clear `pin_handover_since` and `pin_handover_hover`; does NOT retire the held hover. Callers
/// ending the wait must themselves call `retire_the_frozen_hover(held_hover())`.
pub(super) fn disarm_pin_handover() {
    if let Ok(mut meta) = HOST_META.lock() {
        meta.pin_handover_since = None;
        meta.pin_handover_hover = None;
    }
}

/// Pin-teardown exit: take the held frozen hover, disarm the wait, and retire the hover
/// (`retire_the_frozen_hover`).
///
/// WHY here: `pin_lifecycle.rs::end_pin_beside_the_state` ends the frozen hover player at close
/// rather than waiting for the first tick's `settle_pin_handover` (which also disarms+retires on
/// finding no pin), mirroring `video_retire.rs::settle_the_retirement_for_a_pin_that_is_going`.
/// SAFETY: called on the pin teardown path; touches this app's own windows/processes only.
pub(super) unsafe fn settle_the_handover_for_a_pin_that_is_going() {
    let frozen = held_hover();
    disarm_pin_handover();
    retire_the_frozen_hover(frozen);
}

/// Test-only: overwrite `pin_handover_since` to test timeout bounds without waiting
/// `VIDEO_START_WAIT_SECS`.
#[cfg(test)]
pub(super) fn stand_pin_handover_armed_at(since: Option<Instant>) {
    if let Ok(mut meta) = HOST_META.lock() {
        meta.pin_handover_since = since;
    }
}

/// Result of one `settle_pin_handover` tick.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinHandover {
    /// No handover armed, still waiting inside the bound, or pin gone/collapsed (that call disarms and
    /// retires the frozen hover). No show/probe side effects beyond that.
    Waiting,
    /// Frame proved (or overtaken: pin's own window already visible). Arm disarmed and frozen hover
    /// retired; when not overtaken the pin is shown with chrome hidden; if not user-held the hosted
    /// player is unpaused and loop clock/transport rebased to the frozen second.
    HandedOver,
    /// `!is_video_process_running()` or `VIDEO_START_WAIT_SECS` elapsed. Arm disarmed and frozen hover
    /// retired; `event_loop.rs` ends the pin with `Reason::MediaGone` unless a pin request is queued.
    Failed,
}

/// UNIT: seconds (1.0). Max `|time-pos - hover second|` accepted by `the_hosted_frame_is_presented`.
/// WHY: mpv frame timestamps land on frame pts, not the seek target (a 12.345 seek may show 12.000).
/// The player starts paused with `--hr-seek=yes --pause` (`video_launch::mpv_args`), so this is
/// seek-granularity slack, not a swap-race tolerance.
const PIN_HANDOVER_FRAME_SECS: f64 = 1.0;

/// True when hosted `pid` has a proved picture: short-circuits true if `pid != 0 && presented_pid == pid`
/// (per-player latch); else requires `the_hosted_player_is_drawing(pid)` (hosted pid + live source
/// window), then either `!mpv_ipc::answers_properties(pid)` (no pipe, e.g. ffplay: window is the proof)
/// or cached `vo-configured == "true"` via `the_players_picture(pid)`. Sets the latch on proof;
/// `note_hosted_player` (new player), `promote_the_hover_film_host` pre-set, and teardown clear it.
pub(super) fn the_hosted_frame_is_up(pid: u32) -> bool {
    if pid != 0 && HOST_ATOMICS.presented_pid.load(Ordering::SeqCst) == pid {
        return true;
    }
    if !the_hosted_player_is_drawing(pid) {
        return false;
    }
    // No IPC pipe (e.g. ffplay): the live source window is the whole proof of a picture; latch and return.
    if !mpv_ipc::answers_properties(pid) {
        HOST_ATOMICS.presented_pid.store(pid, Ordering::SeqCst);
        return true;
    }

    // GOTCHA: `the_players_picture` does two mpv IPC property reads (each bounded by `READ_WAIT` = 10 ms)
    // and caches for `THE_PLAYER_IS_ASKED_EVERY` (250 ms; 0 in tests). This is called per tick and per
    // pointer move (`refresh_pin_chrome`); uncached asks against a player busy decoding its first frames
    // would stall the hand.
    if !the_players_picture(pid).is_some_and(|picture| picture.configured) {
        return false;
    }
    HOST_ATOMICS.presented_pid.store(pid, Ordering::SeqCst);
    true
}

/// UNIT: milliseconds (250). Cache lifetime of `the_players_picture`'s two `mpv_ipc::get_property`
/// probes (`vo-configured`, `time-pos`): at most 4 asks/s per player. Not a wait bound; callers use
/// `VIDEO_START_WAIT_SECS`. Each probe is a pipe round trip bounded by `mpv_ipc::READ_WAIT` (10 ms).
const THE_PLAYER_IS_ASKED_EVERY: Duration = Duration::from_millis(250);

/// Cache lifetime for `the_players_picture`: `THE_PLAYER_IS_ASKED_EVERY` in production,
/// `Duration::ZERO` under `cfg(test)` so tests standing successive answers for the same pid re-ask.
fn the_players_answer_stands_for() -> Duration {
    if cfg!(test) {
        Duration::ZERO
    } else {
        THE_PLAYER_IS_ASKED_EVERY
    }
}

/// Probe result of a hosted player's own picture state (`the_players_picture`): `asked` is the probe
/// `Instant`; `second` is `time-pos` in seconds (`None` when answered unavailable).
#[derive(Clone, Copy)]
struct ThePlayersPicture {
    pid: u32,
    asked: Instant,
    configured: bool,
    second: Option<f64>,
}

/// Return the cached picture probe for `pid` while fresher than `the_players_answer_stands_for()`,
/// else probe `vo-configured` (`== "true"`) and `time-pos` (parse seconds) via `mpv_ipc::get_property`,
/// store in `HOST_META.players_picture`, and return `Some`. Missing pipe/unavailable properties yield
/// `configured=false` / `second=None` ("not proved yet"); no wait beyond one `READ_WAIT` per probe.
fn the_players_picture(pid: u32) -> Option<ThePlayersPicture> {
    let now = Instant::now();
    if let Ok(meta) = HOST_META.lock() {
        if let Some(held) = meta.players_picture {
            if held.pid == pid && now.duration_since(held.asked) < the_players_answer_stands_for() {
                return Some(held);
            }
        }
    }

    let asked = ThePlayersPicture {
        pid,
        asked: now,
        configured: mpv_ipc::get_property(pid, "vo-configured").as_deref() == Some("true"),
        second: mpv_ipc::get_property(pid, "time-pos").and_then(|answer| answer.parse().ok()),
    };
    if let Ok(mut meta) = HOST_META.lock() {
        meta.players_picture = Some(asked);
    }
    Some(asked)
}

/// True when `pid`'s video output is configured for a frame: `!mpv_ipc::answers_properties(pid)`
/// (no pipe: window is the proof) or `vo-configured == "true"`. Live query (no cache). Same property
/// `the_hosted_frame_is_up` reads via `the_players_picture`; used by
/// `pin_film_thumbnail.rs::the_source_can_draw` when a freshly adopted replacement has no second yet.
pub(super) fn the_players_output_is_configured(pid: u32) -> bool {
    !mpv_ipc::answers_properties(pid)
        || mpv_ipc::get_property(pid, "vo-configured").as_deref() == Some("true")
}

/// True when hosted `pid` stands on the hover-frozen second `at`: `the_players_picture(pid).second`
/// is Some (`time-pos`) within `PIN_HANDOVER_FRAME_SECS`, AND `the_hosted_frame_is_up(pid)` (player
/// source up + `vo-configured`, or no pipe). Both facts required: a source window is not a picture
/// and a time-pos is not a drawn frame. Unanswered reads return false (= keep waiting), bounded
/// externally by `VIDEO_START_WAIT_SECS`. Player starts paused at `at` (`video_launch::mpv_args`), so
/// this holds until `settle_pin_handover` unpauses it (unless user-held).
pub(super) fn the_hosted_frame_is_presented(pid: u32, at: f64) -> bool {
    let Some(picture) = the_players_picture(pid) else {
        return false;
    };
    let Some(seconds) = picture.second else {
        return false;
    };

    the_hosted_frame_is_up(pid) && (seconds - at).abs() <= PIN_HANDOVER_FRAME_SECS
}

/// Poll one tick of the hover->pin handover wait for a hosted film (armed by `arm_pin_handover`).
///
/// Paths:
/// - not armed -> `Waiting`
/// - `!pinned() || pin_is_collapsed()` -> disarm + retire frozen hover -> `Waiting`
/// - frame proved (`the_hosted_player_is_drawing(pid) && the_hosted_frame_is_presented(pid, seconds)`)
///   or (no frozen hover) `the_host_is_drawing() || !the_hover_window_is_up()`, or pin's own window
///   already visible (overtaken) -> disarm; if not overtaken: chrome hidden + `show_pinned_window`;
///   retire frozen hover; unless `pinned_is_held()`, unpause hosted player, rebase
///   `video_hw::rebase_video_loop_clock_to`, `update_pin_transport(released(seconds))` -> `HandedOver`
/// - `!is_video_process_running()` or elapsed >= `VIDEO_START_WAIT_SECS` -> disarm + retire frozen
///   hover -> `Failed`
/// - else -> `Waiting`
///
/// ORDER: retire the frozen hover before unpausing the hosted player (same sound at same second;
/// unpause posts to the new process while kill terminates the old, so reversed the old is audible
/// until the kill lands). One shot: every terminal path disarms.
/// SAFETY: called from the preview loop tick; touches this app's own windows and child processes.
pub(super) unsafe fn settle_pin_handover() -> PinHandover {
    let Some(since) = HOST_META
        .lock()
        .ok()
        .and_then(|meta| meta.pin_handover_since)
    else {
        return PinHandover::Waiting;
    };
    let frozen = held_hover();

    // Pin gone or collapsed: another road owns the teardown; disarm, retire the frozen hover, return
    // Waiting (not Failed).
    if !pinned() || pin_is_collapsed() {
        disarm_pin_handover();
        retire_the_frozen_hover(frozen);
        return PinHandover::Waiting;
    }

    // Handover trigger: frozen hover's hosted frame proved, or the pin's own window already visible
    // (overtaken: shown by a box change/restore/etc. before its first frame proved; just end the hover).
    // A failed read is not-yet, not error.
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let overtaken = the_pins_own_window_is_on_the_screen();
    // No frozen hover (pass before the first frame): host drawing at all is the handover; if the hover
    // window is already gone, show the pin rather than wait behind nothing.
    let the_waited_picture_is_up = match frozen {
        Some(frozen) => {
            the_hosted_player_is_drawing(pid) && the_hosted_frame_is_presented(pid, frozen.seconds)
        }
        None => the_host_is_drawing() || !the_hover_window_is_up(),
    };
    if overtaken || the_waited_picture_is_up {
        note_pin_trace!(
            "handover handed over after {}ms{}",
            since.elapsed().as_millis(),
            if overtaken {
                " (the pin was already up)"
            } else {
                ""
            },
        );
        disarm_pin_handover();
        if !overtaken {
            // Handover is the pin's first frame, not an arrival: hide chrome (pointer asks strips later,
            // `refresh_pin_chrome`). An already-on-screen (overtaken) pin keeps its chrome.
            with_pin(|pin| pin.chrome = PinChrome::hidden());
            unsafe { show_pinned_window(pinned_window()) };
        }

        // NOTE: nothing is asked of the source window here — it was placed once at its own size on
        // adoption; the pin's box is only a thumbnail destination rect (`pin_film_thumbnail::the_band_was_placed`).

        // ORDER: retire the frozen hover BEFORE unpausing the hosted player. Both would sound the same
        // frame at the same second; unpause posts to the new process while kill terminates the old, so
        // reversed the old is audible until the kill lands (echo of the handover frame). Pin window is up.
        retire_the_frozen_hover(frozen);

        // Unless the pin is user-held (`pinned_is_held`), release the `--pause` hold: first movement of the
        // frame. Rebase loop clock and transport to `frozen.seconds` because they started at launch and
        // counted the wait (`video_hw::rebase_video_loop_clock_to`, `PinTransport::released`).
        if let Some(frozen) = frozen.filter(|_| !pinned_is_held()) {
            mpv_ipc::set_paused(pid, false);
            video_hw::rebase_video_loop_clock_to(pid, frozen.seconds);
            update_pin_transport(|transport| transport.released(frozen.seconds));
        }
        return PinHandover::HandedOver;
    }

    // Hosted player process gone: error rather than still-starting -> Failed (`event_loop` ends the pin
    // with `Reason::MediaGone`).
    if !is_video_process_running() {
        disarm_pin_handover();
        retire_the_frozen_hover(frozen);
        return PinHandover::Failed;
    }

    // No proved frame at `VIDEO_START_WAIT_SECS` (10 s): fail the wait (trace, disarm, retire frozen hover).
    if since.elapsed() >= Duration::from_secs(VIDEO_START_WAIT_SECS) {
        note_pin_trace!(
            "handover failed: no frame after {}ms",
            since.elapsed().as_millis()
        );
        disarm_pin_handover();
        retire_the_frozen_hover(frozen);
        return PinHandover::Failed;
    }

    PinHandover::Waiting
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `the_show_is_new` dedups trace lines: true on first show, visibility flip, or host change; false
    /// on an unchanged repeat.
    #[test]
    fn a_host_show_is_written_when_it_changes_and_not_on_every_pass() {
        assert!(
            the_show_is_new(None, 0x2000, true),
            "the first show of a run is the state it began in"
        );
        assert!(
            !the_show_is_new(Some((0x2000, true)), 0x2000, true),
            "and an answer that has not moved is not written on every tick"
        );
        assert!(
            the_show_is_new(Some((0x2000, true)), 0x2000, false),
            "a hide is a change"
        );
        assert!(
            the_show_is_new(Some((0x2000, true)), 0x3000, true),
            "and so is another host"
        );
    }

    /// `the_drawing_trace_is_due`: any change of `(pid, host, drawing)` writes immediately; an unchanged
    /// answer writes only after `HOSTED_DRAWING_TRACE_EVERY` (1 s) as heartbeat.
    #[test]
    fn a_hosted_drawing_answer_is_traced_on_change_and_once_a_second_otherwise() {
        let now = Instant::now();
        let answer = (7, 0x2000, true, now);
        assert!(
            the_drawing_trace_is_due(None, answer, now),
            "the first answer of a run is the state it began in"
        );
        assert!(
            !the_drawing_trace_is_due(Some(answer), answer, now + Duration::from_millis(200)),
            "and an answer that has not moved is not written on every tick"
        );
        assert!(
            the_drawing_trace_is_due(Some(answer), answer, now + HOSTED_DRAWING_TRACE_EVERY),
            "the heartbeat is what says the tick is still asking it"
        );
        assert!(
            the_drawing_trace_is_due(
                Some(answer),
                (7, 0x2000, false, now + Duration::from_millis(1)),
                now + Duration::from_millis(1)
            ),
            "a transition is never missed, however soon after the last line it is: a player that
             draws and stops and draws again is three answers and not one"
        );
        assert!(
            the_drawing_trace_is_due(
                Some(answer),
                (8, 0x2000, true, now + Duration::from_millis(1)),
                now + Duration::from_millis(1)
            ),
            "and another player is another answer"
        );
        assert!(
            the_drawing_trace_is_due(
                Some(answer),
                (7, 0x3000, true, now + Duration::from_millis(1)),
                now + Duration::from_millis(1)
            ),
            "as is the same player in another host"
        );
    }
}
