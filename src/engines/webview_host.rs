//! Shared WebView2 STA host layer for `src/engines/webview_preview.rs` (hover SVG/font/HTML pages)
//! and `src/engines/pdf_viewer.rs` (pinned Full Mode PDFs).
//!
//! Owns: COM STA apartment guard (`StaApartment`), Win32 message pumps (`pump_messages`,
//! `pump_until`), host window class registration/creation, WebView2 environment/controller
//! creation, browser-PID attribution, `WebView2Host` bounds/visibility controls, `PlacementSync`,
//! and the `NavigationCompleted` reveal state machine (`RevealState`/`RevealStep`).

use std::path::Path;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc;
use std::sync::Mutex;
use std::time::{Duration, Instant};

use webview2_com::Microsoft::Web::WebView2::Win32::{
    CreateCoreWebView2EnvironmentWithOptions, ICoreWebView2, ICoreWebView2Controller,
    ICoreWebView2Environment, ICoreWebView2EnvironmentOptions,
    ICoreWebView2NavigationCompletedEventHandler, ICoreWebView2_19, ICoreWebView2_3,
    COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_LOW, COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_NORMAL,
};
use webview2_com::{
    CoreWebView2EnvironmentOptions, CreateCoreWebView2ControllerCompletedHandler,
    CreateCoreWebView2EnvironmentCompletedHandler, NavigationCompletedEventHandler,
};
use windows::core::{Interface, PCWSTR};
use windows::Win32::Foundation::{E_POINTER, HWND, RECT};
use windows::Win32::System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED};
use windows::Win32::System::WinRT::EventRegistrationToken;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, DispatchMessageW, GetClientRect, GetMessageW, KillTimer,
    PeekMessageW, RegisterClassW, SetTimer, SetWindowPos, ShowWindow, TranslateMessage, MSG,
    PM_NOREMOVE, PM_REMOVE, SET_WINDOW_POS_FLAGS, SW_HIDE, SW_SHOWNOACTIVATE, WINDOW_EX_STYLE,
    WNDCLASSW, WNDPROC, WS_POPUP,
};

use crate::app::engine_processes;

/// Screen-space rectangle (pixels) a WebView2 host window is placed in.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) struct Area {
    pub(crate) x: i32,
    pub(crate) y: i32,
    pub(crate) width: i32,
    pub(crate) height: i32,
}

/// RAII COM STA apartment + primed Win32 message queue for a WebView2 host thread.
///
/// INVARIANT: entered on the host thread before any WebView2/controller call; `Drop` calls
/// `CoUninitialize` on that same thread.
pub(crate) struct StaApartment;

impl StaApartment {
    /// Initialize COM as STA and prime this thread's message queue (`PeekMessageW(..., PM_NOREMOVE)`)
    /// so another thread's `PostThreadMessageW` is not refused. `CoInitializeEx` result is ignored.
    pub(crate) fn enter() -> Self {
        let _ = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
        let mut message = MSG::default();
        unsafe {
            let _ = PeekMessageW(&mut message, None, 0, 0, PM_NOREMOVE);
        }
        Self
    }
}

impl Drop for StaApartment {
    fn drop(&mut self) {
        unsafe {
            CoUninitialize();
        }
    }
}

/// Non-blocking Win32 message pump for the thread that owns WebView2 controllers: drains
/// `PeekMessageW(..., PM_REMOVE)` and dispatches. WebView2 callbacks arrive on this thread's queue.
pub(crate) fn pump_messages() {
    let mut message = MSG::default();
    unsafe {
        while PeekMessageW(&mut message, None, 0, 0, PM_REMOVE).as_bool() {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }
}

/// Why a bounded message-pump wait ended without an answer.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Unanswered {
    /// `timeout` elapsed before `probe` returned `Some`.
    TimedOut,
    /// `GetMessageW` returned <= 0 (`WM_QUIT` or error): the thread's message queue is gone.
    Gone,
}

/// Pump this thread's messages until `probe` returns `Some`, `timeout` expires, or the queue ends
/// (`Unanswered::Gone`).
///
/// GOTCHA: the thread timer (`SetTimer` with a NULL HWND) exists only so `GetMessageW` returns a
/// `WM_TIMER` at the deadline instead of blocking forever; `timer` must be a nonzero id distinct per
/// concurrent wait on this thread, and `KillTimer` runs on every exit path. `timeout` truncates to ms.
pub(crate) fn pump_until<T>(
    timeout: Duration,
    timer: usize,
    mut probe: impl FnMut() -> Option<T>,
) -> Result<T, Unanswered> {
    let started = Instant::now();
    let mut message = MSG::default();

    unsafe {
        let _ = SetTimer(HWND::default(), timer, timeout.as_millis() as u32, None);
    }

    let answer = loop {
        if let Some(answer) = probe() {
            break Ok(answer);
        }

        if started.elapsed() >= timeout {
            break Err(Unanswered::TimedOut);
        }

        let mut answered = false;
        unsafe {
            let retrieved = GetMessageW(&mut message, HWND::default(), 0, 0);
            if retrieved.0 > 0 {
                let _ = TranslateMessage(&message);
                DispatchMessageW(&message);
                answered = true;
            }
        }

        if !answered {
            break Err(Unanswered::Gone);
        }
    };

    unsafe {
        let _ = KillTimer(HWND::default(), timer);
    }

    answer
}

/// Register a Win32 window class once per process (`registered` latches via swap).
///
/// GOTCHA: `RegisterClassW` failure is ignored and `registered` stays latched; the failure surfaces
/// later as `create_host_window` returning `None`.
pub(crate) fn register_host_class(registered: &AtomicBool, class_name: PCWSTR, wnd_proc: WNDPROC) {
    if registered.swap(true, Ordering::AcqRel) {
        return;
    }

    let class = WNDCLASSW {
        lpfnWndProc: wnd_proc,
        lpszClassName: class_name,
        ..Default::default()
    };

    unsafe {
        let _ = RegisterClassW(&class);
    }
}

/// Create a `WS_POPUP` host window at `area` (screen pixels); no `WS_VISIBLE` (starts hidden).
/// `None` if `CreateWindowExW` fails (e.g. the class was not registered).
pub(crate) fn create_host_window(
    ex_style: WINDOW_EX_STYLE,
    class_name: PCWSTR,
    title: PCWSTR,
    area: Area,
    owner: Option<HWND>,
) -> Option<HWND> {
    unsafe {
        CreateWindowExW(
            ex_style,
            class_name,
            title,
            WS_POPUP,
            area.x,
            area.y,
            area.width,
            area.height,
            owner.unwrap_or_default(),
            None,
            None,
            None,
        )
        .ok()
    }
}

/// Remaining duration until `deadline` (`Duration::ZERO` once expired).
pub(crate) fn remaining(deadline: Instant) -> Duration {
    deadline.saturating_duration_since(Instant::now())
}

/// Snapshot current browser child PIDs of this process before starting a new WebView2 instance.
pub(crate) fn snapshot_browser_pids() -> Vec<u32> {
    engine_processes::processes_named_by_parent(engine_processes::BROWSER_IMAGE, std::process::id())
}

/// Browser child PIDs that appeared after `before` was snapshotted.
pub(crate) fn new_browser_pids(before: &[u32]) -> Vec<u32> {
    snapshot_browser_pids()
        .into_iter()
        .filter(|pid| !before.contains(pid))
        .collect()
}

/// Serializes environment creation and its browser-PID snapshot/diff across both WebView2 engines of
/// this process (`src/engines/webview_preview` and `src/engines/pdf_viewer.rs`), so neither can
/// attribute the other's newly spawned browser processes. Poison recovered.
static ENVIRONMENT_CREATION: Mutex<()> = Mutex::new(());

/// Create a WebView2 environment under `user_data_folder` with `arguments`, bounded by `deadline`,
/// and return the browser child PIDs spawned during the call.
///
/// ORDER: snapshot `before` -> create environment -> diff `new_browser_pids`, all under
/// `ENVIRONMENT_CREATION`; two concurrent creations in this process would otherwise attribute each
/// other's PIDs. CONTRACT: the returned PID list is computed even when environment creation fails,
/// so the caller can record or end what was spawned instead of leaving it unowned.
pub(crate) fn create_environment_and_new_browsers(
    user_data_folder: &Path,
    deadline: Instant,
    arguments: &str,
) -> (Option<ICoreWebView2Environment>, Vec<u32>) {
    let _creating = ENVIRONMENT_CREATION
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let before = snapshot_browser_pids();
    let environment = create_environment(user_data_folder, deadline, arguments);
    let spawned = new_browser_pids(&before);
    (environment, spawned)
}

/// Create a WebView2 environment with `arguments` under `user_data_folder`, bounded by `deadline`.
///
/// GOTCHA: an elevated run appends `--no-sandbox`, without which WebView2/Chromium refuses to start
/// its browser process from a higher-integrity token (`crate::app::elevation::is_elevated`) — no
/// SVG, font, HTML or PDF preview at all. Safe here because the browser only draws local files this
/// app opened in windows this app controls, and `BROWSER_ARGUMENTS`
/// (`src/engines/webview_preview/api.rs`) passes `--host-resolver-rules="MAP * ~NOTFOUND"` so no
/// remote host is reachable. Appended here (not per caller) so hover and PDF engines get the same
/// rule. Returns `None` on async error or channel timeout.
pub(crate) fn create_environment(
    user_data_folder: &Path,
    deadline: Instant,
    arguments: &str,
) -> Option<ICoreWebView2Environment> {
    let folder = wide(&user_data_folder.to_string_lossy());
    let (sender, receiver) = mpsc::channel();

    let arguments = if crate::app::elevation::is_elevated() {
        format!("{arguments} --no-sandbox")
    } else {
        arguments.to_string()
    };

    let options = CoreWebView2EnvironmentOptions::default();
    unsafe {
        options.set_additional_browser_arguments(arguments);
    }
    let options: ICoreWebView2EnvironmentOptions = options.into();

    CreateCoreWebView2EnvironmentCompletedHandler::wait_for_async_operation(
        Box::new(move |handler| unsafe {
            CreateCoreWebView2EnvironmentWithOptions(
                PCWSTR::null(),
                PCWSTR(folder.as_ptr()),
                Some(&options),
                &handler,
            )
            .map_err(webview2_com::Error::WindowsError)
        }),
        Box::new(move |error_code, environment| {
            error_code?;
            let _ = sender.send(environment.ok_or_else(|| windows::core::Error::from(E_POINTER)));
            Ok(())
        }),
    )
    .ok()?;

    receiver.recv_timeout(remaining(deadline)).ok()?.ok()
}

/// Create a WebView2 controller bound to `hwnd`, bounded by `deadline` via channel `recv_timeout`.
/// Returns `None` on async error or timeout. Call on the host STA thread that owns the HWND.
pub(crate) fn create_controller(
    environment: ICoreWebView2Environment,
    hwnd: HWND,
    deadline: Instant,
) -> Option<ICoreWebView2Controller> {
    let (sender, receiver) = mpsc::channel();

    CreateCoreWebView2ControllerCompletedHandler::wait_for_async_operation(
        Box::new(move |handler| unsafe {
            environment
                .CreateCoreWebView2Controller(hwnd, &handler)
                .map_err(webview2_com::Error::WindowsError)
        }),
        Box::new(move |error_code, controller| {
            error_code?;
            let _ = sender.send(controller.ok_or_else(|| windows::core::Error::from(E_POINTER)));
            Ok(())
        }),
    )
    .ok()?;

    receiver.recv_timeout(remaining(deadline)).ok()?.ok()
}

/// Subscribe a `NavigationCompleted` handler that calls `callback(args.IsSuccess())`.
///
/// CONTRACT: returns the handler object and its token; the caller must keep the handler alive and
/// later call `remove_NavigationCompleted(token)` (dropping the handler does not unsubscribe).
/// `IsSuccess` failure or missing args reports `false`.
pub(crate) fn register_navigation_completed(
    webview: &ICoreWebView2,
    mut callback: impl FnMut(bool) + 'static,
) -> Option<(
    ICoreWebView2NavigationCompletedEventHandler,
    EventRegistrationToken,
)> {
    let handler = NavigationCompletedEventHandler::create(Box::new(move |_sender, args| {
        let mut arrived = windows::Win32::Foundation::BOOL(0);
        unsafe {
            let _ = args.is_some_and(|args| args.IsSuccess(&mut arrived).is_ok());
        }
        callback(arrived.as_bool());
        Ok(())
    }));

    let mut token = EventRegistrationToken::default();
    unsafe {
        webview.add_NavigationCompleted(&handler, &mut token).ok()?;
    }

    Some((handler, token))
}

/// Local absolute path as a `file://` URL, stripping `\\?\` verbatim prefixes.
///
/// Delegates to `crate::paths::file_url` (the single encoder shared with custom preview's
/// `Path Method` = `file_url`, `src/config/config/custom_presets.rs::CustomPathMethod::FileUrl`).
/// `None` for non-absolute paths.
pub(crate) fn file_url(path: &Path) -> Option<String> {
    crate::paths::file_url(path)
}

/// NUL-terminated UTF-16 buffer for Win32 / WebView2 APIs.
pub(crate) fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Owning surface for a host HWND + WebView2 controller + WebView.
///
/// INVARIANT: `close` is idempotent (`closed` latch); controller and HWND live until then.
pub(crate) struct WebView2Host {
    hwnd: HWND,
    controller: ICoreWebView2Controller,
    webview: ICoreWebView2,
    closed: bool,
}

impl WebView2Host {
    pub(crate) fn new(
        hwnd: HWND,
        controller: ICoreWebView2Controller,
        webview: ICoreWebView2,
    ) -> Self {
        Self {
            hwnd,
            controller,
            webview,
            closed: false,
        }
    }

    pub(crate) fn hwnd(&self) -> HWND {
        self.hwnd
    }

    pub(crate) fn controller(&self) -> &ICoreWebView2Controller {
        &self.controller
    }

    pub(crate) fn webview(&self) -> &ICoreWebView2 {
        &self.webview
    }

    /// Set controller bounds to `(0, 0, area.width, area.height)`; `area.x`/`area.y` are ignored
    /// (controller bounds are client-relative). Callers move the HWND separately (`move_window`).
    pub(crate) fn set_bounds(&self, area: Area) {
        unsafe {
            let _ = self.controller.SetBounds(RECT {
                left: 0,
                top: 0,
                right: area.width,
                bottom: area.height,
            });
        }
    }

    /// Set controller bounds to the host window's current client rect, clamped to at least 1x1;
    /// leaves bounds unchanged if `GetClientRect` fails.
    pub(crate) fn set_bounds_to_client(&self) {
        let mut client = RECT::default();
        if unsafe { GetClientRect(self.hwnd, &mut client) }.is_err() {
            return;
        }

        unsafe {
            let _ = self.controller.SetBounds(RECT {
                left: 0,
                top: 0,
                right: client.right.max(1),
                bottom: client.bottom.max(1),
            });
        }
    }

    /// Toggle controller visibility (`SetIsVisible`), which stops browser rendering when false;
    /// `show_window` toggles the HWND instead.
    pub(crate) fn set_visible(&self, visible: bool) {
        unsafe {
            let _ = self.controller.SetIsVisible(visible);
        }
    }

    /// Show (`SW_SHOWNOACTIVATE`) or hide (`SW_HIDE`) the host HWND; never steals focus.
    pub(crate) fn show_window(&self, visible: bool) {
        unsafe {
            let _ = ShowWindow(self.hwnd, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE });
        }
    }

    pub(crate) fn move_window(&self, area: Area, insert_after: HWND, flags: SET_WINDOW_POS_FLAGS) {
        unsafe {
            let _ = SetWindowPos(
                self.hwnd,
                insert_after,
                area.x,
                area.y,
                area.width,
                area.height,
                flags,
            );
        }
    }

    /// Resume a suspended WebView (`ICoreWebView2_3::Resume`); no-op on runtimes lacking it or on error.
    pub(crate) fn resume(&self) {
        if let Ok(webview) = self.webview.cast::<ICoreWebView2_3>() {
            unsafe {
                let _ = webview.Resume();
            }
        }
    }

    /// Ask the browser to lower its working set (`..._LOW`) while hidden.
    /// CONTRACT: `false` when the runtime lacks `ICoreWebView2_19` or the HRESULT failed — an
    /// unsupported request is never reported as success.
    pub(crate) fn lower_memory_target(&self) -> bool {
        let Ok(webview) = self.webview.cast::<ICoreWebView2_19>() else {
            return false;
        };
        unsafe { webview.SetMemoryUsageTargetLevel(COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_LOW) }
            .is_ok()
    }

    /// Restore the browser's normal memory target (`..._NORMAL`) before showing or navigating again;
    /// same `false` contract as `lower_memory_target`.
    pub(crate) fn restore_memory_target(&self) -> bool {
        let Ok(webview) = self.webview.cast::<ICoreWebView2_19>() else {
            return false;
        };
        unsafe { webview.SetMemoryUsageTargetLevel(COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_NORMAL) }
            .is_ok()
    }

    /// Close the controller then destroy the host HWND, idempotently (`closed` latch).
    /// ORDER: `controller.Close()` before `DestroyWindow(hwnd)`.
    pub(crate) fn close(&mut self) {
        if self.closed {
            return;
        }
        self.closed = true;

        unsafe {
            let _ = self.controller.Close();
            let _ = DestroyWindow(self.hwnd);
        }
    }
}

/// Tracks the latest placement box, whether its size changed, and whether a box has been recorded
/// since the last `reset_placed` (navigation).
#[derive(Clone, Copy, Debug)]
pub(crate) struct PlacementSync {
    area: Area,
    last_size: Option<(i32, i32)>,
    placed: bool,
}

impl PlacementSync {
    pub(crate) fn new(area: Area) -> Self {
        Self {
            area,
            last_size: None,
            placed: false,
        }
    }

    pub(crate) fn area(&self) -> Area {
        self.area
    }

    pub(crate) fn placed(&self) -> bool {
        self.placed
    }

    /// Clear `placed` on a new navigation so `RevealState::navigated` waits for a fresh box.
    pub(crate) fn reset_placed(&mut self) {
        self.placed = false;
    }

    /// Record a new placement box; `true` when `(width, height)` differs from the previous recorded
    /// size (always `true` on the first record). Sets `placed = true`.
    pub(crate) fn record(&mut self, area: Area) -> bool {
        let size = (area.width, area.height);
        let resized = self.last_size != Some(size);
        self.area = area;
        self.last_size = Some(size);
        self.placed = true;
        resized
    }
}

/// `NavigationCompleted` reveal state machine for hosted WebView2 viewers; currently used by
/// `src/engines/pdf_viewer.rs` (not `webview_preview`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum RevealState {
    /// Created hidden and navigating; not yet revealed.
    Arriving,
    /// Document arrived and window is visible.
    Shown,
    /// Window hidden/minimized and controller suspended.
    Suspended,
    /// Closed; terminal state.
    Closed,
}

/// Action owed by a [`RevealState`] transition; `Nothing` = no-op.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum RevealStep {
    Reveal,
    Suspend,
    Resume,
    Close,
    Nothing,
}

impl RevealState {
    /// Feed a `NavigationCompleted` outcome; returns the owed [`RevealStep`].
    ///
    /// CONTRACT: only acts in `Arriving` (else `Nothing`); `!arrived` -> `Closed` + `Close`
    /// immediately; otherwise stays `Arriving` (`Nothing`) until both `arrived` and a box has been
    /// `placed` since navigation, then `Shown` + `Reveal`.
    pub(crate) fn navigated(&mut self, arrived: bool, placed: bool) -> RevealStep {
        if *self != Self::Arriving {
            return RevealStep::Nothing;
        }

        if !arrived {
            *self = Self::Closed;
            return RevealStep::Close;
        }

        if !placed {
            return RevealStep::Nothing;
        }

        *self = Self::Shown;
        RevealStep::Reveal
    }

    /// Reconcile `Shown`/`Suspended` with whether the host is on screen: `Shown`+false ->
    /// `Suspended`+`Suspend`; `Suspended`+true -> `Shown`+`Resume`; otherwise `Nothing`.
    pub(crate) fn settle(&mut self, on_screen: bool) -> RevealStep {
        match (*self, on_screen) {
            (Self::Shown, false) => {
                *self = Self::Suspended;
                RevealStep::Suspend
            }
            (Self::Suspended, true) => {
                *self = Self::Shown;
                RevealStep::Resume
            }
            _ => RevealStep::Nothing,
        }
    }

    /// Move to `Closed` once (from any state): first call returns `Close`, later calls `Nothing`.
    pub(crate) fn closed(&mut self) -> RevealStep {
        if *self == Self::Closed {
            return RevealStep::Nothing;
        }

        *self = Self::Closed;
        RevealStep::Close
    }

    pub(crate) fn is_arriving(self) -> bool {
        self == Self::Arriving
    }

    pub(crate) fn is_closed(self) -> bool {
        self == Self::Closed
    }

    pub(crate) fn is_up(self) -> bool {
        matches!(self, Self::Shown | Self::Suspended)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reveal_state_waits_for_both_navigation_and_placement() {
        let mut state = RevealState::Arriving;
        assert_eq!(state.navigated(true, false), RevealStep::Nothing);
        assert!(state.is_arriving());

        assert_eq!(state.navigated(true, true), RevealStep::Reveal);
        assert_eq!(state, RevealState::Shown);
        assert!(state.is_up());

        assert_eq!(state.settle(false), RevealStep::Suspend);
        assert_eq!(state, RevealState::Suspended);
        assert!(state.is_up());

        assert_eq!(state.settle(true), RevealStep::Resume);
        assert_eq!(state, RevealState::Shown);

        assert_eq!(state.closed(), RevealStep::Close);
        assert!(state.is_closed());
        assert_eq!(state.closed(), RevealStep::Nothing);
    }

    #[test]
    fn reveal_state_closes_immediately_on_failed_navigation() {
        let mut state = RevealState::Arriving;
        assert_eq!(state.navigated(false, false), RevealStep::Close);
        assert!(state.is_closed());
    }

    #[test]
    fn placement_sync_detects_resizes_and_tracks_placed_flag() {
        let initial = Area {
            x: 10,
            y: 20,
            width: 400,
            height: 300,
        };
        let mut sync = PlacementSync::new(initial);
        assert!(!sync.placed());

        assert!(sync.record(initial));
        assert!(sync.placed());

        let moved = Area {
            x: 50,
            y: 80,
            ..initial
        };
        assert!(!sync.record(moved));
        assert_eq!(sync.area(), moved);

        let resized = Area {
            width: 600,
            ..moved
        };
        assert!(sync.record(resized));
        assert_eq!(sync.area(), resized);

        sync.reset_placed();
        assert!(!sync.placed());
    }
}
