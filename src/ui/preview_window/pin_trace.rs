//! Pin/preview diagnostic trace: one timestamped line per pin-road event appended to
//! `std::env::temp_dir()/rhp-pin-trace.log` when `RHP_PIN_TRACE` is set, plus a test-build line
//! recorder (`NOTED`).
//!
//! Covers take-up, film host and player window, hide/end, band writes, swap boxes, film thumbnail,
//! show/skip/raise decisions, and the messages a pin's window or film host receives
//! (`note_a_message_of_a_window`, with windows named by `window_name` and foreign windows
//! described by `a_window_description` / `what_is_above`).
//!
//! GATE: `asked()` reads `RHP_PIN_TRACE` once and caches it; `wanted()` is `asked() || cfg!(test)`.
//! The macro formats/writes only when `asked()`, so a non-test run without the variable builds no
//! line. XREF: `src/shell/explorer_hook/probe_trace.rs::note_a_pin_trace_line` appends to the same
//! file from the hook process with the same `{secs}.{millis:03} {line}` format.

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Once;

use windows::Win32::Foundation::{CloseHandle, HWND, LPARAM, WPARAM};
use windows::Win32::System::Threading::{
    OpenProcess, QueryFullProcessImageNameW, PROCESS_NAME_WIN32, PROCESS_QUERY_LIMITED_INFORMATION,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{GetFocus, IsWindowEnabled};
use windows::Win32::UI::WindowsAndMessaging::{
    GetClassNameW, GetForegroundWindow, GetWindow, GetWindowThreadProcessId, IsIconic,
    IsWindowVisible, GW_HWNDPREV, SC_CLOSE, SC_MINIMIZE, SC_RESTORE, SIZE_MAXIMIZED,
    SIZE_MINIMIZED, SIZE_RESTORED, WA_ACTIVE, WA_CLICKACTIVE, WA_INACTIVE, WM_ACTIVATE,
    WM_ACTIVATEAPP, WM_CLOSE, WM_ENABLE, WM_KILLFOCUS, WM_MOUSEACTIVATE, WM_NCACTIVATE,
    WM_QUERYOPEN, WM_SETFOCUS, WM_SHOWWINDOW, WM_SIZE, WM_SYSCOMMAND,
};

static READ: Once = Once::new();
static ASKED: AtomicBool = AtomicBool::new(false);

/// Whether `RHP_PIN_TRACE` is set in this process (`var_os().is_some()`; presence is enough).
/// INVARIANT: read once on first call (`Once`) and cached in `ASKED`; later env changes are not seen.
pub(super) fn asked() -> bool {
    READ.call_once(|| {
        ASKED.store(
            std::env::var_os("RHP_PIN_TRACE").is_some(),
            Ordering::Relaxed,
        );
    });
    ASKED.load(Ordering::Relaxed)
}

/// Append one `{stamp} {line}` record to `std::env::temp_dir()/rhp-pin-trace.log` and flush.
/// UNIT: stamp = UNIX epoch seconds with a 3-digit millisecond fraction (`{secs}.{millis:03}`),
/// not milliseconds. Open/write/flush errors are ignored; the file is created if missing.
/// XREF: same file and format as `src/shell/explorer_hook/probe_trace.rs::note_a_pin_trace_line`.
pub(super) fn write(line: &str) {
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|elapsed| format!("{}.{:03}", elapsed.as_secs(), elapsed.subsec_millis()))
        .unwrap_or_else(|_| "-".to_string());
    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(std::env::temp_dir().join("rhp-pin-trace.log"))
    {
        use std::io::Write;
        let _ = writeln!(file, "{stamp} {line}");
        let _ = file.flush();
    }
}

/// Whether a trace line is going anywhere: `asked()` or `cfg!(test)` (`NOTED`).
/// Callers ask this before computing trace-only locals (`what_is_above`, `a_window_description`,
/// `GetFocus`, formatted words) so a run without `RHP_PIN_TRACE` skips that work. `asked()` alone
/// would be false under test, where `note_pin_trace!` still records every line.
pub(super) fn wanted() -> bool {
    asked() || cfg!(test)
}

/// Which of this app's windows `hwnd` names, as one word for a trace line: `"host"` (film host),
/// `"pin"` (the pin's own window), `"preview"` (`PREVIEW_HWND`), `"bubble"` (collapsed pin's
/// bubble), `"stand-in"` (taskbar button window), `"other"` (any other window), `"none"` (null).
///
/// INVARIANT: reads only atomically published handles (`film_host`, `pinned`, `pinned_window`,
/// `PREVIEW_HWND`, `pin_bubble::showing_bubble_window`, `pin_taskbar::showing_taskbar_window`) and
/// never takes the pin lock (`PIN_STATE`) or `CONFIG`, so window procedures may call it while
/// answering a message about the pin. `showing_bubble_window`/`showing_taskbar_window` do call
/// `IsWindowVisible` on their own handle.
/// ORDER/GOTCHA: `pin` is checked before `preview`: a pin standing in the preview's window answers
/// `pinned_window()` with `PREVIEW_HWND`, and checking `preview` first would name it `"preview"`.
pub(super) fn window_name(hwnd: HWND) -> &'static str {
    if hwnd.0.is_null() {
        return "none";
    }

    if super::pin_film_host::film_host() == Some(hwnd) {
        return "host";
    }

    // ORDER: pin before preview — a pin in `PREVIEW_HWND` answers `pinned_window()` with that
    // window; the other order would name it `preview` (see `pin_lifecycle::pinned_window`).
    if super::pinned() && super::pinned_window() == hwnd {
        return "pin";
    }

    if HWND(super::PREVIEW_HWND.load(Ordering::SeqCst) as *mut _) == hwnd {
        return "preview";
    }

    if super::pin_bubble::showing_bubble_window() == Some(hwnd) {
        return "bubble";
    }

    if super::pin_taskbar::showing_taskbar_window() == Some(hwnd) {
        return "stand-in";
    }

    "other"
}

/// Describe `hwnd` for a trace line: `"none"` for null, this app's own window name
/// (`window_name`) when it names one, `"invalid"` when `GetClassNameW` fails (stale/destroyed
/// handle), else `class:pid (image)` or `class:pid` when `process_image_name` fails.
/// WHY class, not title: the class identifies the program, while a title is the file's (and may
/// hold a sensitive name). Foreground descriptions answer "which program was in front".
/// COST: `GetClassNameW` + `GetWindowThreadProcessId` + `OpenProcess`/`QueryFullProcessImageNameW`/
/// `CloseHandle` for foreign windows. Hot message paths gate behind `wanted()`. Calls inside
/// `note_pin_trace!` arguments are only evaluated when `asked()` (non-test) or under `cfg(test)`;
/// `video_playback::trace_the_raised_film_with` is the exception, running its `line` closure
/// (which calls `what_is_above`/`a_window_description`) on a changed answer regardless of
/// `RHP_PIN_TRACE`.
pub(super) fn a_window_description(hwnd: HWND) -> String {
    if hwnd.0.is_null() {
        return "none".to_string();
    }

    // This app's own windows are named by `window_name` before any class/pid query.
    let ours = window_name(hwnd);
    if ours != "other" {
        return ours.to_string();
    }

    let mut name = [0u16; 128];
    // SAFETY: GetClassNameW only reads the window's class name; a window being destroyed or a
    // stale handle returns 0, which is mapped to `invalid` rather than faulting.
    let length = unsafe { GetClassNameW(hwnd, &mut name) };
    if length <= 0 {
        return "invalid".to_string();
    }

    let class = String::from_utf16_lossy(&name[..length as usize]);
    let mut pid = 0u32;
    // SAFETY: GetWindowThreadProcessId only reads the desktop's pid bookkeeping for the window.
    unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
    match process_image_name(pid) {
        Some(image) => format!("{class}:{pid} ({image})"),
        None => format!("{class}:{pid}"),
    }
}

/// Base file name of the image `pid` runs (`QueryFullProcessImageNameW`, `PROCESS_NAME_WIN32`),
/// or `None` when the process cannot be opened or queried (elevated, protected or exited).
fn process_image_name(pid: u32) -> Option<String> {
    let mut name = [0u16; 260];
    let mut length = name.len() as u32;
    // SAFETY: PROCESS_QUERY_LIMITED_INFORMATION is the least privilege that answers the query;
    // OpenProcess may fail for elevated/protected/exited pids, mapped to `None`. The handle is
    // closed before returning on both outcomes.
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let asked = QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        );
        let _ = CloseHandle(process);
        asked.ok()?;
    }

    let path = String::from_utf16_lossy(&name[..length as usize]);
    Some(path.rsplit(['\\', '/']).next().unwrap_or(&path).to_string())
}

/// The window directly above `hwnd` in the z-order, described (`GetWindow(GW_HWNDPREV)`), or
/// `"none"` when there is none (front-most, null or stale handle).
/// XREF: `note_a_message_of_a_window` (`above=`), `video_playback::ensure_video_window_topmost`,
/// `pin_film_host::{place_the_pin_in_the_band, trace_the_host_show}`, `pin_lifecycle` band/raise/
/// chase/show lines, `pin_window` end/collapse lines.
pub(super) fn what_is_above(hwnd: HWND) -> String {
    // SAFETY: GetWindow only reads desktop z-order bookkeeping; null (front-most or invalid handle)
    // is described as `none` by `a_window_description`.
    let above = unsafe { GetWindow(hwnd, GW_HWNDPREV) }.unwrap_or_default();
    a_window_description(above)
}

/// Whether `msg` is one a click on the pair's taskbar button could deliver and so is traced:
/// `WM_ACTIVATE`, `WM_SETFOCUS`, `WM_KILLFOCUS`, `WM_ACTIVATEAPP`, `WM_NCACTIVATE`,
/// `WM_SYSCOMMAND`, `WM_SIZE`, `WM_SHOWWINDOW`, `WM_QUERYOPEN`, `WM_MOUSEACTIVATE`, `WM_ENABLE`,
/// `WM_CLOSE`.
/// WHY: paint/erase/cursor/pointer/thumbnail/placement traffic is most of a message run and none
/// of it is the button; `WM_WINDOWPOSCHANGED` in particular is the placement tick's own because
/// the pair is re-positioned constantly.
fn a_click_could_be_this(msg: u32) -> bool {
    matches!(
        msg,
        WM_ACTIVATE
            | WM_SETFOCUS
            | WM_KILLFOCUS
            | WM_ACTIVATEAPP
            | WM_NCACTIVATE
            | WM_SYSCOMMAND
            | WM_SIZE
            | WM_SHOWWINDOW
            | WM_QUERYOPEN
            | WM_MOUSEACTIVATE
            | WM_ENABLE
            | WM_CLOSE
    )
}

/// Windows' documented name for a traced message (`"other"` for anything else), so a log can be
/// read against the Win32 documentation.
fn the_messages_name(msg: u32) -> &'static str {
    match msg {
        WM_ACTIVATE => "WM_ACTIVATE",
        WM_SETFOCUS => "WM_SETFOCUS",
        WM_KILLFOCUS => "WM_KILLFOCUS",
        WM_ACTIVATEAPP => "WM_ACTIVATEAPP",
        WM_NCACTIVATE => "WM_NCACTIVATE",
        WM_SYSCOMMAND => "WM_SYSCOMMAND",
        WM_SIZE => "WM_SIZE",
        WM_SHOWWINDOW => "WM_SHOWWINDOW",
        WM_QUERYOPEN => "WM_QUERYOPEN",
        WM_MOUSEACTIVATE => "WM_MOUSEACTIVATE",
        WM_ENABLE => "WM_ENABLE",
        WM_CLOSE => "WM_CLOSE",
        _ => "other",
    }
}

/// Decode `wParam` of a traced message where it carries a named value: activation state
/// (`WM_ACTIVATE` low word), system command (`WM_SYSCOMMAND & 0xFFF0`), or size (`WM_SIZE`).
/// CONTRACT: `"-"` for any other message (raw `wparam` is printed separately in the line); an
/// unrecognised value is printed as its decimal number.
fn the_messages_word(msg: u32, wparam: WPARAM) -> String {
    match msg {
        // UNIT: low word = activation state; high word = minimized flag, ignored here (a minimized
        // window returning is the same activation; see
        // `pin_film_host::answer_an_activation_of_the_host`).
        WM_ACTIVATE => match (wparam.0 & 0xFFFF) as u32 {
            WA_ACTIVE => "WA_ACTIVE".to_string(),
            WA_CLICKACTIVE => "WA_CLICKACTIVE".to_string(),
            WA_INACTIVE => "WA_INACTIVE".to_string(),
            other => other.to_string(),
        },
        // UNIT: low 4 bits are Shell flags; mask `0xFFF0` as
        // `pin_film_host::the_shell_put_the_host_down` does.
        WM_SYSCOMMAND => match (wparam.0 & 0xFFF0) as u32 {
            SC_MINIMIZE => "SC_MINIMIZE".to_string(),
            SC_RESTORE => "SC_RESTORE".to_string(),
            SC_CLOSE => "SC_CLOSE".to_string(),
            other => other.to_string(),
        },
        WM_SIZE => match wparam.0 as u32 {
            SIZE_MINIMIZED => "SIZE_MINIMIZED".to_string(),
            SIZE_RESTORED => "SIZE_RESTORED".to_string(),
            SIZE_MAXIMIZED => "SIZE_MAXIMIZED".to_string(),
            other => other.to_string(),
        },
        _ => "-".to_string(),
    }
}

/// Trace one message a pin window or its film host receives when `a_click_could_be_this(msg)` and
/// `wanted()`: what a click on the pair's taskbar button actually delivers (assumed roads: host
/// activation, Shell `SC_MINIMIZE`, `SIZE_MINIMIZED`; see `pin_film_host::the_shell_put_the_host_down`).
///
/// Fields after the message: `arg` (`the_messages_word`), raw `wparam`/`lparam`, `own-host`
/// (`film_host() == Some(hwnd)`), `window` (`window_name`), `pinned`, `collapsed`
/// (`pin_is_collapsed`, takes the pin lock), `pin-window` (`pin_is_its_own_window`),
/// `always-on-top` (`pin_always_on_top`, reads `CONFIG`), `visible`/`iconic`/`enabled`
/// (`IsWindowVisible`/`IsIconic`/`IsWindowEnabled`), `foreground`/`focus` (`a_window_description`),
/// `above` (`what_is_above`).
/// WHY: the same `WM_ACTIVATE` is the caret handover when `!pin_is_focused()` (see
/// `pin_film_host::answer_an_activation_of_the_host`) and the taskbar minimize when the pin holds
/// the keyboard (see `pin_film_host::answer_a_second_click_on_the_hosts_button`).
/// CONTRACT: `subject` is the window's label in the line (`"film host"` from
/// `pin_film_host::answer_a_host`, `"pin"` from `window_proc::window_proc`); answers nothing.
pub(super) fn note_a_message_of_a_window(
    subject: &str,
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) {
    // ORDER: message filter first (cheap, rejects most messages), then `wanted()` so the
    // trace-only locals below are skipped when tracing is off.
    if !a_click_could_be_this(msg) || !wanted() {
        return;
    }

    // SAFETY: GetForegroundWindow/GetFocus/GetWindow have no preconditions and cannot fault; a
    // window that is not this app's is described, not named (`a_window_description`).
    let foreground = unsafe { GetForegroundWindow() };
    let focus = unsafe { GetFocus() };
    let above = what_is_above(hwnd);
    note_pin_trace!(
        "{subject} msg {} arg={} wparam={} lparam={} own-host={} window={} pinned={} collapsed={} \
         pin-window={} always-on-top={} visible={} iconic={} enabled={} foreground={} focus={} \
         above={above}",
        the_messages_name(msg),
        the_messages_word(msg, wparam),
        wparam.0,
        lparam.0,
        (super::pin_film_host::film_host() == Some(hwnd)) as u8,
        window_name(hwnd),
        super::pinned() as u8,
        super::pin_is_collapsed() as u8,
        super::pin_is_its_own_window() as u8,
        super::pin_always_on_top() as u8,
        // SAFETY: read-only queries on a window handle; an invalid handle reports false.
        unsafe { IsWindowVisible(hwnd) }.as_bool() as u8,
        unsafe { IsIconic(hwnd) }.as_bool() as u8,
        unsafe { IsWindowEnabled(hwnd) }.as_bool() as u8,
        a_window_description(foreground),
        a_window_description(focus),
    );
}

/// File name of `path` as a lossy `String`, or `"-"` when there is none (root/`..`).
/// WHY: trace lines keep only the file name; the folder is shared noise and full paths are long.
pub(super) fn path_name(path: &std::path::Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_else(|| "-".to_string())
}

/// Format a screen box as `<W>x<H>+<X>+<Y>` from `(left, top, right, bottom)`: the one spelling
/// every trace box uses, so a swap box and a take-up box compare directly.
/// UNIT: pixels; X/Y follow a literal `+` (negative coordinates render as `+-N`).
/// XREF: `pin_swap::note_a_swap_box`.
pub(super) fn a_box(region: super::ScreenRegion) -> String {
    let (left, top, right, bottom) = region;
    format!("{}x{}+{}+{}", right - left, bottom - top, left, top)
}

/// A pin's bound as a trace word: the longest side in px, or `"none"` while the pin has no bound.
/// XREF: `pin_model::PinnedPreview::bound`.
pub(super) fn a_bound(bound: Option<i32>) -> String {
    bound
        .map(|bound| bound.to_string())
        .unwrap_or_else(|| "none".to_string())
}

/// Test-build log of every `note_pin_trace!` line, independent of `RHP_PIN_TRACE`, so tests assert
/// on the road rather than on a log file. Mirrors `src/ui/preview_window/mpv_ipc.rs::NOTED`.
#[cfg(test)]
static NOTED: std::sync::Mutex<Vec<String>> = std::sync::Mutex::new(Vec::new());

/// Push one line into `NOTED`; poisoned lock is ignored.
#[cfg(test)]
pub(super) fn note_a_line_for_a_test(line: String) {
    if let Ok(mut noted) = NOTED.lock() {
        noted.push(line);
    }
}

/// Clone of `NOTED`, or empty on a poisoned lock.
#[cfg(test)]
pub(super) fn noted_lines() -> Vec<String> {
    NOTED.lock().map(|noted| noted.clone()).unwrap_or_default()
}

/// Clear `NOTED`; poisoned lock is ignored.
#[cfg(test)]
pub(super) fn clear_noted() {
    if let Ok(mut noted) = NOTED.lock() {
        noted.clear();
    }
}

/// Write one trace line, formatting only where it goes somewhere: non-test builds format only when
/// `asked()`; test builds always format and push to `NOTED` (and also write when `asked()`).
/// GOTCHA: the macro does not check `wanted()`; callers must pre-gate trace-only locals with
/// `wanted()` (see `wanted`). In test builds with `RHP_PIN_TRACE` set the format runs twice.
macro_rules! note_pin_trace {
    ($($line:tt)*) => {{
        if super::pin_trace::asked() {
            super::pin_trace::write(&format!($($line)*));
        }
        #[cfg(test)]
        super::pin_trace::note_a_line_for_a_test(format!($($line)*));
    }};
}

pub(super) use note_pin_trace;

#[cfg(test)]
mod tests {
    use super::*;

    /// A window is named, never numbered: null -> `"none"`, unknown -> `"other"`, with no pin
    /// state set (handle comparisons only, safe from a window procedure).
    #[test]
    fn a_window_is_named_by_what_this_app_knows_of_it() {
        assert_eq!(
            window_name(HWND(std::ptr::null_mut())),
            "none",
            "the handle that names no window is named none rather than other"
        );
        assert_eq!(
            window_name(HWND(0x5EED_1EAF as *mut _)),
            "other",
            "and a window of nobody's that this app knows nothing of is other"
        );
    }

    /// Null handle -> `"none"`; a stale handle -> `"invalid"` from `a_window_description` and
    /// `"none"` from `what_is_above` (no z-order neighbour).
    #[test]
    fn a_window_no_question_can_be_asked_about_is_still_described() {
        assert_eq!(a_window_description(HWND(std::ptr::null_mut())), "none");
        assert_eq!(
            a_window_description(HWND(0x5EED_1EAF as *mut _)),
            "invalid",
            "a handle no class can be read of names nothing any more"
        );
        assert_eq!(what_is_above(HWND(0x5EED_1EAF as *mut _)), "none");
    }
}
