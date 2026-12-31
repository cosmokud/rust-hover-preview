use std::path::{Path, PathBuf};
use std::sync::atomic::Ordering;
use std::sync::mpsc::{self, Receiver};
use std::time::{Duration, Instant};

use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2Environment, ICoreWebView2_3};
use webview2_com::TrySuspendCompletedHandler;
use windows::core::{Interface, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, RECT};
use windows::Win32::UI::WindowsAndMessaging::{
    DestroyWindow, GetClientRect, GetWindowLongPtrW, SetLayeredWindowAttributes, SetWindowLongPtrW,
    GWL_EXSTYLE, HWND_BOTTOM, HWND_NOTOPMOST, HWND_TOPMOST, LWA_ALPHA, SET_WINDOW_POS_FLAGS,
    SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SWP_SHOWWINDOW,
};

use super::api::{
    drop_placement, is_wanted, note_document_failed, page_runs, publish, publish_rect, wanted_area,
    Area, Placement, Wanted, BROWSER_ARGUMENTS, BROWSER_PID, HOST_HWND, LAST_TIMINGS,
    RUNNING_DOCUMENT,
};
use super::engine::trace;
use super::environment::{
    background_color, configure, create_controller, create_host_window, ex_style_for, file_version,
    register_class, remaining, set_scripts, user_data_folder, wide, HOST_CREATION_TIMEOUT,
    SOURCE_ALPHA,
};
use super::pages::{font_page, frame_page, html_page};

use crate::app::engine_processes;
use crate::config::config::TransparentBackground;
use crate::engines::webview_host::{
    create_environment_and_new_browsers, pump_until, register_navigation_completed, PlacementSync,
    Unanswered, WebView2Host,
};
use crate::formats::font_formats;
use crate::formats::text_formats;
use crate::readers::font_preview;

/// One hover engine instance: the shared `WebView2Host` surface, the WebView2 environment, and
/// the held-document state.
pub(super) struct Host {
    surface: WebView2Host,
    environment: ICoreWebView2Environment,
    /// Held document `(path, background, face)`: set only on `Arrival::Arrived` in `show`; cleared
    /// on superseded/failed/timed-out navigation and in `close`.
    current: Option<(PathBuf, TransparentBackground, usize)>,
    /// Last box asked for (`PlacementSync`): `record` reports whether the size changed, which
    /// decides the resize-only `SetBounds` in `place`.
    placement: PlacementSync,
    /// Whether the last `put_window` placed the window as the pin's source (layered, click-through,
    /// bottom of z-order; size never changed again); `place` skips `SetBounds` while true.
    a_source: bool,
    /// Browser PIDs spawned by this host's creation attempt (recorded in `engine_processes` by
    /// `SpawnedBrowsers::new`): ended by `Host::drop` via `end_browsers`, or early by `close` when
    /// `hung`.
    browser_pids: Vec<u32>,
    /// Set by `show` on `Arrival::TimedOut`; `is_hung` is read by `engine_thread`
    /// (`src/engines/webview_preview/engine.rs::engine_thread`) to close this host.
    hung: bool,
    /// True only when `TrySuspendCompleted` answered success in `suspend`; cleared in `wake` before
    /// `Resume`. A refused or timed-out suspend leaves it false so the next `hide` retries.
    suspended: bool,
}

/// RAII guard for a `Host::create` attempt's host HWND: `Drop` calls `DestroyWindow` while armed,
/// i.e. on an early `?` return (environment/controller/`CoreWebView2`) before `WebView2Host::new`
/// takes ownership. Disarmed right after `WebView2Host::new`; `WebView2Host::close` destroys the
/// HWND from then on.
struct PendingHostWindow {
    hwnd: HWND,
    armed: bool,
}

impl PendingHostWindow {
    fn new(hwnd: HWND) -> Self {
        Self { hwnd, armed: true }
    }

    /// Hand HWND ownership to `WebView2Host`; `WebView2Host::close` destroys it from now on.
    fn disarm(&mut self) {
        self.armed = false;
    }
}

impl Drop for PendingHostWindow {
    fn drop(&mut self) {
        // Only an attempt that never disarmed still owns its window here.
        if self.armed {
            unsafe {
                let _ = DestroyWindow(self.hwnd);
            }
        }
    }
}

/// Drain `pids`: still-running processes are ended with `engine_processes::terminate_owned`, dead
/// ones forgotten with `engine_processes::forget`.
/// WHY: a browser spawned by a failed creation attempt, or one that outlived its controller, would
/// otherwise outlive the engine/app it was started for (ending the browser ends its own
/// children). Callers: `SpawnedBrowsers::drop`, `Host::close` (hung hosts only), `Host::drop`.
fn end_browsers(pids: &mut Vec<u32>) {
    for pid in pids.drain(..) {
        if engine_processes::is_running(pid) {
            engine_processes::terminate_owned(pid);
        } else {
            engine_processes::forget(pid);
        }
    }
}

/// Owns the browser PIDs a `Host::create` attempt spawned: `new` calls
/// `engine_processes::record(BROWSER_IMAGE, pid)` for each; `take` hands them to the `Host`;
/// `Drop` calls `end_browsers` on whatever remains (early return before `take`).
struct SpawnedBrowsers {
    pids: Vec<u32>,
}

impl SpawnedBrowsers {
    fn new(pids: Vec<u32>) -> Self {
        for pid in &pids {
            engine_processes::record(engine_processes::BROWSER_IMAGE, *pid);
        }
        Self { pids }
    }

    fn first(&self) -> u32 {
        self.pids.first().copied().unwrap_or(0)
    }

    fn take(mut self) -> Vec<u32> {
        std::mem::take(&mut self.pids)
    }
}

impl Drop for SpawnedBrowsers {
    fn drop(&mut self) {
        end_browsers(&mut self.pids);
    }
}

impl Host {
    /// Create a host: register the window class, create the hidden host HWND, then within one
    /// `HOST_CREATION_TIMEOUT` deadline create the WebView2 environment
    /// (`create_environment_and_new_browsers`: `ENVIRONMENT_CREATION` lock shared with the PDF
    /// viewer), create the controller (retries below), obtain `CoreWebView2`, apply
    /// `environment::configure`, and publish `LAST_TIMINGS`/`HOST_HWND`/`BROWSER_PID`.
    /// CONTRACT: `None` on any failure; `PendingHostWindow`/`SpawnedBrowsers` clean up the window
    /// and spawned browsers on early return. `trace` writes only when `RHP_WEBVIEW_TRACE` is set.
    pub(super) fn create() -> Option<Self> {
        register_class();

        let folder = user_data_folder();
        std::fs::create_dir_all(&folder).ok()?;

        let window = create_host_window();
        trace(&format!(
            "host: window {:?} (last error {})",
            window.is_some(),
            windows::core::Error::from_win32().code().0
        ));
        let hwnd = window?;
        let mut window_guard = PendingHostWindow::new(hwnd);

        // Single deadline for the whole creation attempt
        // (`src/engines/webview_preview/environment.rs::HOST_CREATION_TIMEOUT`, 20 s from now):
        // `create_environment_and_new_browsers` and every `create_controller` call bound their
        // async wait by `remaining(deadline)`; a runtime that has not answered by then is absent.
        let deadline = Instant::now() + HOST_CREATION_TIMEOUT;

        // ORDER: `create_environment_and_new_browsers` snapshots existing browser child PIDs,
        // creates the environment, and diffs new PIDs under the process-wide
        // `ENVIRONMENT_CREATION` lock (`src/engines/webview_host.rs`), so a PDF pin's browser
        // (`src/engines/pdf_viewer.rs`) starting beside this one cannot be attributed wrongly.
        let started = Instant::now();
        let (environment, spawned_browsers) =
            create_environment_and_new_browsers(&folder, deadline, BROWSER_ARGUMENTS);
        let spawned_browsers = SpawnedBrowsers::new(spawned_browsers);
        trace(&format!(
            "host: environment {:?} in {} ms",
            environment.is_some(),
            started.elapsed().as_millis()
        ));
        let environment = environment?;
        let environment_ms = started.elapsed().as_millis() as u64;

        let started = Instant::now();
        // A controller is refused with `ERROR_INVALID_STATE` while another browser holds this
        // run's profile folder (`environment::user_data_folder` is per-run `<pid>`, so only this
        // run's stale controller or a shared `RHP_WEBVIEW_PROFILE` can collide; retries stay
        // valid). Up to 4 asks total: the first immediately (it is
        // `create_controller` that spends the deadline), retries after `250 * asked` ms sleeps
        // (250/500/750 ms), each capped at `remaining(deadline)`. A silent browser consumes the
        // shared deadline instead of getting a fresh per-call clock, so retries stop at the same
        // point; if all fail, `engine_thread` calls `note_failure` and stands the engine down.
        let mut controller = create_controller(environment.clone(), hwnd, deadline);
        let mut asked = 1;

        while controller.is_none() && asked < 4 && Instant::now() < deadline {
            std::thread::sleep(Duration::from_millis(250 * asked).min(remaining(deadline)));

            controller = create_controller(environment.clone(), hwnd, deadline);
            asked += 1;
        }

        trace(&format!(
            "host: controller {:?} in {} ms",
            controller.is_some(),
            started.elapsed().as_millis()
        ));
        let controller = controller?;
        let controller_ms = started.elapsed().as_millis() as u64;

        let webview = match unsafe { controller.CoreWebView2() } {
            Ok(webview) => webview,
            Err(_) => {
                unsafe {
                    let _ = controller.Close();
                }
                return None;
            }
        };
        configure(&webview);

        // The WebView2 loader starts the browser as a child of this process
        // (`processes_named_by_parent`), so it is attributed to this host and recorded in
        // `engine_processes` by `SpawnedBrowsers::new` (kill-on-close job + persisted run state)
        // like the Office engines. GOTCHA: it must not outlive the app however the app ends.
        // `BROWSER_PID` below publishes the first PID for hit tests.
        let browser_pid = spawned_browsers.first();
        let browser_pids = spawned_browsers.take();
        trace(&format!("host: browser {browser_pid}"));

        if let Ok(mut timings) = LAST_TIMINGS.lock() {
            timings.environment_ms = environment_ms;
            timings.controller_ms = controller_ms;
        }

        let surface = WebView2Host::new(hwnd, controller, webview);
        window_guard.disarm();

        let host = Self {
            surface,
            environment,
            current: None,
            placement: PlacementSync::new(Area {
                x: 0,
                y: 0,
                width: 1,
                height: 1,
            }),
            a_source: false,
            browser_pids,
            hung: false,
            suspended: false,
        };

        // Publish the HWND (`api::HOST_HWND` aliases the cross-process seam fact
        // `src/app/seam.rs::ENGINE_HWND`): hit tests compare it with the window under the pointer
        // and its children (`src/ui/preview_window/pin_drag.rs::engine_window_is_at`).
        // `BROWSER_PID` covers browser-owned windows outside the HWND tree. Both are cleared to 0
        // in `close`/`Drop`.
        HOST_HWND.store(hwnd.0 as isize, Ordering::Release);
        BROWSER_PID.store(browser_pid, Ordering::Release);

        Some(host)
    }

    /// Draw the document `wanted` names in its box, or move the window to that box when `current`
    /// already holds the same `(path, background, face)`.
    ///
    /// A document not held — or one whose backdrop or face changed — is navigated to before the
    /// window is put up (`wake` -> controller background + initial bounds -> `navigate`); a window
    /// shown first would still hold the previous file. The four `Arrival` outcomes:
    ///
    /// - `Arrived`: timings recorded, `current` updated; the window is put up in the newest box
    ///   for this generation (`wanted_area`, updated in place by `pages::wanted_here` while the
    ///   pointer moves) — where a wait that followed the pointer ended, not where it started;
    /// - `Superseded`: a newer want displaced this one; nothing of the navigated page goes on
    ///   screen, `current` is cleared (the page file just written may have overwritten the held
    ///   document's), and this returns without touching visibility — the window keeps whatever it
    ///   showed until a `Hide` or the next `Arrived` show replaces it;
    /// - `Failed`: page not written, `register_navigation_completed` failed, `Navigate` failed, or
    ///   the message queue is gone; the engine stays usable and `note_document_failed` ends the
    ///   pending wait;
    /// - `TimedOut`: the browser stopped answering (`NAVIGATION_TIMEOUT`, 15 s); `hung` is set so
    ///   `engine_thread` drops this host, `current` cleared, pending wait ended.
    pub(super) fn show(&mut self, wanted: &Wanted) {
        let Wanted {
            generation,
            path,
            background,
            area,
        } = wanted;
        let (background, area) = (*background, *area);

        // Which face of a font collection the specimen is read at
        // (`font_preview::configured_face`, `src/readers/font_preview/specimen.rs`; `0` for
        // non-fonts). Part of the held-document key `(path, background, face)`, so a setting
        // changed between two hovers of one file forces a re-navigation.
        let face = if font_formats::is_font_file(path) {
            font_preview::configured_face()
        } else {
            0
        };

        // Resume a browser suspended by the last `hide` before anything navigates or becomes
        // visible. ORDER: runtime-documented resume -> visible; `wake` also clears `suspended` so
        // `Host` cannot disagree with the browser. GOTCHA: `Navigate` and `SetIsVisible(true)`
        // each resume a suspended WebView anyway; the explicit resume exists for that state flag.
        self.wake();

        unsafe {
            // `ICoreWebView2Controller2::SetDefaultBackgroundColor`
            // (`environment::background_color`): controller-level colour, not page-level;
            // `Checkerboard` is mid-grey behind the page-painted squares
            // (`src/engines/webview_preview/environment.rs::background_color`).
            if let Ok(controller) = self
                .surface
                .controller()
                .cast::<webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2Controller2>()
            {
                let _ = controller.SetDefaultBackgroundColor(background_color(background));
            }

            // ORDER: set controller bounds before `Navigate` so the document lays out at the
            // target size instead of being drawn small and resized after; set again below from
            // `wanted_area(generation)`. `WebView2Host::set_bounds` ignores x/y (client-relative).
            self.set_bounds(area);
        }

        if self.current.as_ref() != Some(&(path.clone(), background, face)) {
            // WHY the old page stays up during navigation: hiding first would make the preview
            // vanish and come back. The previous document is left only when the hook's own `Hide`
            // arrives (`src/engines/webview_preview/pages.rs::hide` -> `Host::hide`), which takes
            // the window down without waiting for this navigation.
            let started = Instant::now();
            let arrival = self.navigate(path, background, face, *generation);
            trace(&format!(
                "engine: navigate {} {arrival:?} in {} ms",
                path.display(),
                started.elapsed().as_millis()
            ));

            match arrival {
                Arrival::Arrived => {
                    if let Ok(mut timings) = LAST_TIMINGS.lock() {
                        timings.navigate_ms = started.elapsed().as_millis() as u64;
                    }

                    self.current = Some((path.clone(), background, face));
                }
                Arrival::Superseded => {
                    // Superseded: the newer want displaced this one; nothing of the navigated
                    // page goes on screen. `current` is cleared because the page file this
                    // navigation wrote may have overwritten the held document's (same
                    // kind/backdrop filename), so the next want must navigate rather than move.
                    self.current = None;
                    return;
                }
                Arrival::Failed => {
                    // Failed: engine still usable; `note_document_failed` ends the pending hover
                    // wait (`FAILURE_NOTICE`, `api.rs::take_failure_notice`).
                    self.current = None;
                    note_document_failed();
                    return;
                }
                Arrival::TimedOut => {
                    // TimedOut: browser stopped answering (`NAVIGATION_TIMEOUT`, 15 s). Mark
                    // `hung` so `engine_thread` closes this host and the next document creates a
                    // fresh one; end the waiting hover with nothing (`note_document_failed`).
                    self.hung = true;
                    self.current = None;
                    note_document_failed();
                    return;
                }
            }
        }

        // Prefer the newest box for this generation (`wanted_area`; `pages::wanted_here`
        // updates it in place while the pointer moves) so a slow document lands where the hand
        // is now, falling back to the box this `show` was called with.
        let area = wanted_area(*generation).unwrap_or(area);

        // Publish whether the shown document runs (`page_runs`: HTML while `render_html` is
        // on). Read by `window_proc` (`WM_MOUSEACTIVATE` -> `mouse_activate_answers`) and by
        // `put_the_page_style` -> `ex_style_for` (`src/engines/webview_preview/environment.rs`):
        // a running page may activate (`MA_ACTIVATE`, `WS_EX_NOACTIVATE` cleared); every other
        // document is `MA_NOACTIVATE`. Stored before the window is shown so a click on the first
        // frame sees the right answer. Not cleared on hide/close (`api::the_shown_page_runs` ANDs
        // `SHOWING`); the next `show` overwrites it.
        let runs = page_runs(path);
        RUNNING_DOCUMENT.store(runs, Ordering::Release);

        // Record the box so a later `place` whose box only moved gets `resized == false`
        // (`PlacementSync::record`) and skips `SetBounds`.
        self.placement.record(area);

        // Read the window's real client instead of trusting the `placement` record above: the
        // record is the box last *asked for*, while a pin-drawn source is sampled at its actual
        // client. A maximize can move the band without resizing this window (`place` never
        // resizes a source), so record == `area` while the client is still the old, smaller box;
        // comparing the record would skip the `move_window` resize below
        // (`the_window_takes_the_area`).
        let mut client = RECT::default();
        let client = unsafe { GetClientRect(self.surface.hwnd(), &mut client) }
            .ok()
            .map(|()| (client.right - client.left, client.bottom - client.top));

        unsafe {
            self.put_the_page_style();

            self.surface.set_visible(true);

            // ORDER: for a pin source, resize the HWND (`move_window`) BEFORE `set_bounds` tells
            // the controller/browser the box: the client is the surface the pin's band samples
            // and must equal the page layout box (`the_window_takes_the_area`). The ex-style is
            // applied by `put_the_page_style` above, before `set_visible(true)`/`show_window(true)`.
            if self.the_page_is_a_source() && the_window_takes_the_area(client, area) {
                self.surface
                    .move_window(area, HWND::default(), SWP_NOZORDER | SWP_NOACTIVATE);
            }

            self.set_bounds(area);
            self.surface.show_window(true);
            self.put_window(area);
        }

        // Trace area + actual client: a pin-drawn page is sampled at its client, so a mismatch
        // means a band drawn off its source.
        trace(&format!(
            "show client {client:?} area {}x{}+{}+{} source={} runs={runs}",
            area.width, area.height, area.x, area.y, self.a_source
        ));

        publish(Some((path.clone(), area)));
    }

    /// Whether the held page (`current`) is the pin's picture: `preview_window::pinned()`
    /// (`src/ui/preview_window/requests.rs::pinned`) is true and the held document is not a
    /// running page (`!page_runs(path)`).
    ///
    /// CONTRACT: a source window is layered at `SOURCE_ALPHA` (1/255), click-through
    /// (`WS_EX_TRANSPARENT`) and bottom of the z-order (`put_window`, `environment::ex_style_for`),
    /// sampled by the pin through the Shell thumbnail
    /// (`src/ui/preview_window/pin_page_thumbnail.rs::the_page_was_placed`). A running page is
    /// never a source: it is clicked into, and an invisible window cannot be used.
    fn the_page_is_a_source(&self) -> bool {
        crate::ui::preview_window::pinned()
            && self
                .current
                .as_ref()
                .is_some_and(|(path, _, _)| !page_runs(path))
    }

    /// Apply the extended style the shown document needs (`environment::ex_style_for`) and, for a
    /// pin's source, the layered alpha `SOURCE_ALPHA` (1/255).
    ///
    /// WHY called from `show` and every `place`: a pin taken up over an already-shown page never
    /// re-navigates, so a style applied only on show would leave the page as a normal window in
    /// front of the pin it pictures.
    ///
    /// SAFETY: only this host's own HWND is touched; `SetLayeredWindowAttributes` is valid because
    /// `WS_EX_LAYERED` was just set by `ex_style_for(..., source = true)`.
    unsafe fn put_the_page_style(&self) {
        let Some((path, _, _)) = self.current.as_ref() else {
            return;
        };
        let source = self.the_page_is_a_source();

        unsafe {
            let current = GetWindowLongPtrW(self.surface.hwnd(), GWL_EXSTYLE);
            let style = ex_style_for(current, page_runs(path), source);
            if style != current {
                let _ = SetWindowLongPtrW(self.surface.hwnd(), GWL_EXSTYLE, style);
            }
            if source {
                // SAFETY: this app's own window; `WS_EX_LAYERED` was set above by `ex_style_for`,
                // which is what makes the alpha composited (`SOURCE_ALPHA`).
                let _ = SetLayeredWindowAttributes(
                    self.surface.hwnd(),
                    COLORREF(0),
                    SOURCE_ALPHA,
                    LWA_ALPHA,
                );
            }
        }
    }

    /// Place the host window in `area` without ever activating it (`SWP_NOACTIVATE` always).
    ///
    /// Two modes, keyed by `the_page_is_a_source()` (`page_runs` drives both this and the pin's
    /// chrome decision, `src/ui/preview_window/pin_chrome_layout.rs::pin_overlay_chrome`):
    ///
    /// - Source (pin's picture): first placement `move_window(area, HWND_BOTTOM, SWP_NOACTIVATE |
    ///   SWP_SHOWWINDOW)`; later placements `SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE` — moved,
    ///   never resized, reordered or raised (`a_source` latches this). INVARIANT: a source is laid
    ///   out once; its client is the surface the Shell thumbnail samples
    ///   (`src/ui/preview_window/pin_page_thumbnail.rs::the_page_was_placed`), so the client box is
    ///   constant while the page is the picture.
    /// - Normal: `raises(pinned, holds_front)` (`src/ui/preview_window/requests.rs::pinned`,
    ///   `src/ui/preview_window/pin_lifecycle.rs::pin_holds_the_front`) — always `HWND_TOPMOST`,
    ///   plus a second `HWND_NOTOPMOST` call when `pinned && !holds_front` to land at the top of
    ///   the ordinary band.
    ///
    /// WHY the page stands in front of the pin, not behind it: a browser surface behind a layered
    /// window is composited through the band's transparent pixels every frame (black/stuttering
    /// resize); in front it resizes smoothly. The pin loses presses that land on the page, but a
    /// press on the page raises the pin anyway (`src/ui/preview_window/pin_drag.rs::settle_pinned_press`).
    ///
    /// WHY source mode mirrors the film road's one-placement rule
    /// (`src/ui/preview_window/pin_film_thumbnail.rs::place_the_source`): invisible at one part in
    /// 255 and click-through at the bottom of the z-order, placed at the band once and only moved
    /// after that; a drag step is one `SetWindowPos` that changes nothing of the picture sampled.
    pub(super) fn put_window(&mut self, area: Area) {
        if self.the_page_is_a_source() {
            let placed = std::mem::replace(&mut self.a_source, true);
            let (after, flags) = if placed {
                (HWND::default(), SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE)
            } else {
                (HWND_BOTTOM, SWP_NOACTIVATE | SWP_SHOWWINDOW)
            };
            self.surface.move_window(area, after, flags);
            unsafe {
                let mut client = RECT::default();
                let _ = GetClientRect(self.surface.hwnd(), &mut client);
                trace(&format!(
                    "put_window source placed={placed} area {}x{}+{}+{} client {}x{}",
                    area.width,
                    area.height,
                    area.x,
                    area.y,
                    client.right - client.left,
                    client.bottom - client.top
                ));
            }
            return;
        }
        self.a_source = false;

        let raises = raises(
            crate::ui::preview_window::pinned(),
            crate::ui::preview_window::pin_holds_the_front(),
        );
        for raise in raises.into_iter().flatten() {
            self.surface
                .move_window(area, raise.insert_after, raise.flags);
        }
    }

    /// Tell the controller the box the page is rendered in (`WebView2Host::set_bounds`:
    /// client-relative `(0, 0, width, height)`, x/y ignored); the browser lays the page out at
    /// this size. CONTRACT: `place` calls it only when `PlacementSync::record` reports a size
    /// change and `!a_source`; `show` calls it before navigation and again from `wanted_area`.
    pub(super) fn set_bounds(&self, area: Area) {
        self.surface.set_bounds(area);
    }

    /// Whether `current` holds `path` (ignores backdrop/face). `engine.rs::carry_out_placement`
    /// drops a placement published for a document the engine has since swapped away from; moving
    /// the window anyway would put a document the pointer left where the hand let go.
    pub(super) fn holds(&self, path: &Path) -> bool {
        self.current
            .as_ref()
            .is_some_and(|(held, _, _)| held == path)
    }

    /// Whether a `Placement` under a different backdrop than `current`'s is a page rewrite
    /// (`Host::show`) instead of a window move (`Host::place`); `engine.rs::carry_out_placement`
    /// branches on it.
    ///
    /// WHY: all three page builders embed `background.as_str()` in the page filename
    /// (`frame-{bg}.html`, `html-{bg}-{hash}.html`, `font-{bg}-{face}.html`), and two of the four
    /// backdrops are partly page-drawn — checkerboard squares (`pages::checkerboard_style`) and
    /// specimen ink (`pages::specimen_ink`). The browser caches by URL, so a backdrop the page was
    /// not written for is a different page, not just a controller colour. A tray switch behind a
    /// pin arrives as one `Placement` carrying the new background (one rewrite); later pointer
    /// moves carry the same background (moves).
    /// GOTCHA: `src/engines/webview_preview/pages.rs::place` short-circuits on `same_box`
    /// comparing `WANTED.path` and `area` only (background ignored, `BoxChange::Nothing`), so a
    /// same-box backdrop change must arrive via `raise`/`ask_place`, not `place`.
    pub(super) fn needs_page(&self, placement: &Placement) -> bool {
        self.current
            .as_ref()
            .is_some_and(|(_, held, _)| *held != placement.background)
    }

    /// Move the window of the held document to a box that changed under it — pin drag, resize,
    /// maximize, restore or display move (`src/ui/preview_window/pin_geometry.rs::apply_pin_drag`;
    /// `src/engines/webview_preview/pages.rs::place` -> `ask_place` -> `Command::Place`).
    ///
    /// WHY this is not `show`: a drag publishes a box per pointer move while the engine thread
    /// takes one command per pass; full `show`s (wake, controller colour, bounds, visible, window)
    /// queued faster than they drained, and an animating page's compositor fell behind until
    /// drawing stopped following the window and then stopped answering (`NAVIGATION_TIMEOUT`,
    /// `Host::is_hung`).
    ///
    /// CONTRACT: a moved box costs `placement.record`, `put_the_page_style`, `put_window` (one
    /// `SetWindowPos`, two when `pinned && !holds_front`) and `publish_rect`. `SetBounds` runs only
    /// when the size changed and `!a_source`. No `wake`, `set_visible`, `show_window` or
    /// navigation (the raise flags still carry `SWP_SHOWWINDOW`, a no-op on a shown window). The
    /// window stays above the pin's own: the pin is raised on every move and would otherwise cover
    /// the drawing it carries.
    pub(super) fn place(&mut self, placement: &Placement) {
        let resized = self.placement.record(placement.area);

        // A pin taken up over this page is a style change, not a navigation
        // (`put_the_page_style`).
        unsafe { self.put_the_page_style() };

        // INVARIANT: a source is laid out once — never `SetBounds`/resize this window while
        // `a_source` (the Shell samples its client; resizing belongs to the thumbnail destination).
        if resized && !self.a_source {
            self.set_bounds(placement.area);
        }

        self.put_window(placement.area);
        publish_rect(Some(placement.area));
    }

    /// Whether a navigation timed out (`Arrival::TimedOut`, set in `show`); `engine_thread`
    /// (`src/engines/webview_preview/engine.rs::engine_thread`) closes and drops such a host, and
    /// the next document creates a fresh one.
    pub(super) fn is_hung(&self) -> bool {
        self.hung
    }

    /// Take the window down and tell the browser nothing is looking at it:
    /// `show_window(false)` (`ShowWindow(SW_HIDE)`), `set_visible(false)`
    /// (`ICoreWebView2Controller::SetIsVisible`), `publish(None)`, `drop_placement()`, then
    /// `suspend()`.
    ///
    /// WHY `suspend` even when the window was never shown: `show` calls `wake()` before navigating,
    /// so a navigation ending `Superseded`/`Failed`/`TimedOut` returns before `set_visible(true)`
    /// and leaves an awake browser with a hidden window; nothing else would suspend it because the
    /// engine is kept warm between documents. `show_window(false)` on a hidden window is a cheap
    /// no-op and `suspend`'s `suspended` guard keeps repeat hides cheap.
    ///
    /// WHY `publish(None)` before `suspend()`: `suspend` can wait up to `SUSPEND_TIMEOUT` (250 ms)
    /// while the preview loop reads `is_showing`/`showing_path`/`screen_rect` as the preview still
    /// being up; publishing first avoids reporting a preview that is already taken down.
    ///
    /// WHY `drop_placement()`: the window is off screen, so the last drag box must not be applied
    /// to a window that is no longer showing; it also clears `PLACE_ASKED` (`api::drop_placement`).
    pub(super) fn hide(&mut self) {
        self.surface.show_window(false);
        self.surface.set_visible(false);

        // Publish before suspending: `is_showing`, `showing_path` and `screen_rect` are what the
        // preview loop reads as the preview still being up, and `suspend` can block up to
        // `SUSPEND_TIMEOUT` (250 ms); publishing first avoids reporting a preview already taken down.
        publish(None);

        // The window is off screen: discard the last drag box (`drop_placement` clears `PLACED`
        // and `PLACE_ASKED`) so a placement published before this hide cannot be applied to a
        // window that is no longer showing.
        drop_placement();

        self.suspend();
    }

    /// Ask the browser to stop rendering while its window is off screen
    /// (`ICoreWebView2_3::TrySuspend`), so the warm engine between documents (see
    /// `src/engines/webview_preview.rs` module docs) spends no CPU/GPU on an invisible window;
    /// also lowers the memory target (`WebView2Host::lower_memory_target`, `ICoreWebView2_19`).
    ///
    /// ORDER: `hide` hides the controller (`set_visible(false)`) before this. Runtimes without
    /// `ICoreWebView2_3` skip suspension (trace): `SetIsVisible(false)` alone stops frame
    /// production. The `TrySuspendCompleted` answer is awaited up to `SUSPEND_TIMEOUT`
    /// (`wait_for_suspend`).
    ///
    /// INVARIANT: `suspended` becomes true ONLY on `Some(true)` from `wait_for_suspend`; a refusal
    /// (`Some(false)`) or timeout (`None`) leaves it false so the next `hide` asks again (e.g. a
    /// transient refusal such as an open script dialog). `if self.suspended { return; }` makes
    /// repeat hides cheap.
    pub(super) fn suspend(&mut self) {
        if self.suspended {
            return;
        }

        let Ok(webview) = self.surface.webview().cast::<ICoreWebView2_3>() else {
            trace("host: this runtime does not suspend; the controller is hidden and no more");
            return;
        };

        trace("host: asked the browser to suspend");
        let (sender, receiver) = mpsc::channel::<bool>();

        unsafe {
            // The handler drops at exit; safe because the browser holds its own reference. A late
            // answer (after the wait gave up) sends into a dropped `Receiver`; that error is ignored.
            let handler =
                TrySuspendCompletedHandler::create(Box::new(move |_code, is_successful| {
                    let _ = sender.send(is_successful);
                    Ok(())
                }));

            if webview.TrySuspend(&handler).is_err() {
                trace("host: the browser would not be asked to suspend");
                return;
            }
        }

        // A suspended WebView still holds its normal working set; lower it (`ICoreWebView2_19`,
        // `COREWEBVIEW2_MEMORY_USAGE_TARGET_LEVEL_LOW`) since the engine stays warm suspended.
        // `wake` restores it unconditionally.
        if !self.surface.lower_memory_target() {
            trace("host: the browser memory target was not lowered");
        }

        // Record suspended only on `Some(true)`; `Some(false)`/`None` leave `suspended == false` so
        // the next `hide` retries (see `wake` for the inverse).
        match wait_for_suspend(&receiver) {
            Some(true) => {
                trace("host: the browser is suspended");
                self.suspended = true;
            }
            Some(false) => trace("host: the browser refused to suspend"),
            None => trace("host: the browser did not answer the suspend in time"),
        }
    }

    /// Put the browser back to work before the next document: `restore_memory_target` (called even
    /// when not suspended, because `suspend` lowers the target before it knows the answer), then
    /// clear `suspended` and `resume` if it was set (`ICoreWebView2_3::Resume`).
    ///
    /// ORDER: `show` calls this before `Navigate` and before `set_visible(true)` (the runtime's
    /// documented resume order). GOTCHA: `Navigate` and making the view visible each resume a
    /// suspended WebView anyway; the explicit resume keeps `Host.suspended` in agreement with the
    /// browser's real state.
    ///
    /// WHY clear `suspended` before `resume`: a runtime lacking `ICoreWebView2_3` makes `resume` a
    /// no-op (`WebView2Host::resume` ignores errors) and must not leave the host thinking a wake
    /// is owed before every document; resuming a non-suspended WebView is harmless.
    ///
    /// CONTRACT: no test asserts `suspend`/`wake`/`wait_for_suspend` order — they need a live COM
    /// object — so the invariant is on the maintainer.
    pub(super) fn wake(&mut self) {
        // Restore before navigating or showing; runs even when `!suspended` (see doc above).
        if !self.surface.restore_memory_target() {
            trace("host: the browser memory target was not restored");
        }

        if !self.suspended {
            return;
        }

        self.suspended = false;
        self.surface.resume();
    }

    /// Tear down the host: `hide` (publishes `None`, drops placement, suspends), clear `current`,
    /// end `browser_pids` early only when `hung`, close controller + HWND (`WebView2Host::close`,
    /// controller first), clear published HWND/PID. `Drop` still runs afterwards, ending any
    /// remaining PIDs via `end_browsers`.
    pub(super) fn close(&mut self) {
        self.hide();
        self.current = None;

        // Hung browser: end it before `surface.close()`; a healthy browser is ended by `Drop`
        // (`end_browsers` still drains `browser_pids` there).
        if self.hung && !self.browser_pids.is_empty() {
            end_browsers(&mut self.browser_pids);
        }

        self.surface.close();

        // After `surface.close()` the window is destroyed; clear the published HWND/PID so hit
        // tests (`src/ui/preview_window/pin_drag.rs::engine_window_is_at`) do not read a stale handle.
        HOST_HWND.store(0, Ordering::Release);
        BROWSER_PID.store(0, Ordering::Release);

        // Keep `environment` alive until `Host` drops; the browser normally exits with the last
        // controller over it (see `Drop` for the survivor path).
        let _ = &self.environment;
    }

    /// Point the webview at `path` through a generated page of this app's and wait for
    /// `NavigationCompleted`, pumping thread messages while waiting.
    ///
    /// Page kind by path: font -> `pages::font_page` (specimen; `face` selects which face of a
    /// collection is written out), HTML -> `pages::html_page` (own-origin sandboxed iframe; runs),
    /// anything else -> `pages::frame_page` (`<img>` of the document filling the page; non-scripted,
    /// non-interactive). `file_version(path)` is appended as `?v=` to bust the browser cache on edit.
    ///
    /// CONTRACT: `set_scripts(webview, page_runs(path))` runs BEFORE `Navigate` (the document is
    /// read as it loads); `register_navigation_completed`'s handler stays alive until
    /// `remove_NavigationCompleted(token)` after the wait; returns one of the four `Arrival`s and
    /// never waits unbounded (`NAVIGATION_TIMEOUT`, `wait_for_navigation`).
    pub(super) fn navigate(
        &self,
        path: &Path,
        background: TransparentBackground,
        face: usize,
        generation: u64,
    ) -> Arrival {
        let version = file_version(path);
        let page = if font_formats::is_font_file(path) {
            font_page(path, version, background, face)
        } else if text_formats::is_html_extension(path) {
            html_page(path, version, background)
        } else {
            frame_page(path, version, background)
        };

        let Some((page, url)) = page else {
            return Arrival::Failed;
        };

        trace(&format!(
            "engine: page {} for {}",
            page.display(),
            path.display()
        ));
        let url = wide(&url);
        let (sender, receiver) = mpsc::channel();

        // ORDER: `set_scripts` BEFORE `Navigate`: the document is read as it loads, so scripts
        // must be enabled (HTML when `page_runs`) or disabled beforehand; a setting applied after
        // the fact would reach a page that has already drawn itself blank.
        set_scripts(self.surface.webview(), page_runs(path));

        let Some((_handler, token)) =
            register_navigation_completed(self.surface.webview(), move |_| {
                let _ = sender.send(());
            })
        else {
            return Arrival::Failed;
        };

        unsafe {
            let started = self.surface.webview().Navigate(PCWSTR(url.as_ptr()));
            let arrival = if started.is_err() {
                Arrival::Failed
            } else {
                wait_for_navigation(&receiver, generation)
            };

            let _ = self.surface.webview().remove_NavigationCompleted(token);

            arrival
        }
    }
}

/// Whether a document arriving at `area` must resize the window (`true`) or only moves it
/// (`false`): compares the real client size against `area`'s.
///
/// A pin-drawn source is sampled at the window's real *client* (`GetClientRect`), which is also
/// the box the browser lays the page out at; if the client size differs, the Shell stretches the
/// wrong-sized client into the band (page small/squashed with desktop showing around it), so the
/// HWND must take the box (`show` -> `move_window`). A pure move keeps the same client size.
///
/// WHY the caller passes the *actual* client, not `PlacementSync::record`: the record is the last
/// box asked for; a maximize can move the band without resizing this window (`place` never resizes
/// a source), leaving the record equal to `area` while the client is still the old, smaller box —
/// comparing the record would skip the resize and leave a magnified page sampled.
///
/// `None` (`GetClientRect` failed) counts as taking the area (first box).
fn the_window_takes_the_area(client: Option<(i32, i32)>, area: Area) -> bool {
    client != Some((area.width, area.height))
}

/// How a navigation ended; `Host::show` branches on the four outcomes.
#[derive(Clone, Copy, Debug)]
pub(super) enum Arrival {
    /// The page arrived: the document is the one the engine now holds (`current` updated).
    Arrived,
    /// Page could not be written, `register_navigation_completed`/`Navigate` failed, or the
    /// message queue is gone (`Unanswered::Gone`).
    Failed,
    /// A newer want took this one's place while the navigation ran: what was navigated to is a
    /// file the pointer left, so nothing of it goes up and `current` is cleared.
    Superseded,
    /// The browser stopped answering: no `NavigationCompleted` within `NAVIGATION_TIMEOUT`
    /// (`pump_until` `TimedOut`).
    TimedOut,
}

/// How long a navigation may wait for `NavigationCompleted` before the browser is treated as hung.
/// UNIT: 15 s.
///
/// WHY bounded: `NavigationCompleted` is the one wait in this module with no built-in bound; a
/// never-firing event would block the engine thread forever, queue every later document behind
/// it, block the idle TTL timeout (same thread), and leave the previous document on screen. Own
/// local page + local file lands in ms warm / a few hundred ms cold; past this the browser is hung
/// and `Host::show` sets `hung` so `engine_thread` closes it.
const NAVIGATION_TIMEOUT: Duration = Duration::from_secs(15);

/// How long `wait_for_suspend` waits for `TrySuspendCompleted` before giving up on the answer.
/// UNIT: 250 ms.
///
/// WHY short: the runtime calls the handler as soon as the WebView stops, so this is ample and
/// short enough not to stall a pointer moving on. GOTCHA: an unanswered or refused suspend is NOT
/// recorded as suspended — `suspend` leaves `suspended == false` so the next hide asks again; a
/// resume of a non-suspended WebView is harmless (`pump_until`).
const SUSPEND_TIMEOUT: Duration = Duration::from_millis(250);

/// Wait for `NavigationCompleted` (`receiver`), pumping thread messages (`pump_until`):
/// `Some(())` -> `Arrived`; `!is_wanted(generation)` -> `Superseded` (woken by
/// `wake_engine_thread`); `pump_until` `TimedOut` after `NAVIGATION_TIMEOUT` -> `TimedOut`;
/// `pump_until` `Gone` (`GetMessageW <= 0`, queue gone) -> `Failed`.
/// GOTCHA: `NAVIGATION_TIMER` (1) and `SUSPEND_TIMER` (2) must stay distinct nonzero `SetTimer`
/// ids on this thread (`src/engines/webview_host.rs::pump_until`).
fn wait_for_navigation(receiver: &Receiver<()>, generation: u64) -> Arrival {
    const NAVIGATION_TIMER: usize = 1;

    match pump_until(NAVIGATION_TIMEOUT, NAVIGATION_TIMER, || {
        if receiver.try_recv().is_ok() {
            Some(Arrival::Arrived)
        } else if !is_wanted(generation) {
            Some(Arrival::Superseded)
        } else {
            None
        }
    }) {
        Ok(arrival) => arrival,
        Err(Unanswered::TimedOut) => Arrival::TimedOut,
        Err(Unanswered::Gone) => Arrival::Failed,
    }
}

/// Wait up to `SUSPEND_TIMEOUT` for the `TrySuspendCompleted` answer, pumping thread messages
/// (`pump_until`). `Some(success)` when the browser answered; `None` on timeout or message queue
/// gone (`Unanswered::Gone`) — `suspend` treats both `None` cases as not suspended (only the
/// trace differs). A `GetMessageW` pump for the same reason as `wait_for_navigation`.
fn wait_for_suspend(receiver: &Receiver<bool>) -> Option<bool> {
    const SUSPEND_TIMER: usize = 2;

    pump_until(SUSPEND_TIMEOUT, SUSPEND_TIMER, || receiver.try_recv().ok()).ok()
}

impl Drop for Host {
    fn drop(&mut self) {
        // Clear the published preview (`publish(None)` clears `SHOWN`/`SHOWING`/`SHOWING_RECT`)
        // and the seam atomics.
        publish(None);
        HOST_HWND.store(0, Ordering::Release);
        BROWSER_PID.store(0, Ordering::Release);

        // End any browser still running: normally it exits with the last controller over it, but a
        // leftover keeps holding this run's profile folder (`environment::user_data_folder` names
        // folders per run for that reason). `end_browsers` terminates running PIDs
        // (`terminate_owned`) or forgets dead ones; ending the browser ends its own children.
        end_browsers(&mut self.browser_pids);
    }
}

/// One `SetWindowPos` a placement makes: `insert_after` (z-order band) and `flags`.
/// The box is passed to every call; `SWP_NOMOVE | SWP_NOSIZE` in `flags` makes a call ignore it.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct Raise {
    pub(super) insert_after: HWND,
    pub(super) flags: SET_WINDOW_POS_FLAGS,
}

/// Ordered `SetWindowPos` calls for a non-source placement; `None` where no call is made.
///
/// `topmost` is always issued (`HWND_TOPMOST`, `SWP_NOACTIVATE | SWP_SHOWWINDOW`). When
/// `pinned && !holds_front`, a second call with `HWND_NOTOPMOST` (`SWP_NOMOVE | SWP_NOSIZE |
/// SWP_NOACTIVATE`) follows: `HWND_NOTOPMOST` alone is a no-op on a non-topmost window (so it did
/// not raise a pinned page with Always On Top off — measured: the pin reached the foreground and
/// the page stayed under Explorer); claiming topmost then releasing drops the window to the TOP of
/// the ordinary band instead of leaving it where it was.
pub(super) fn raises(pinned: bool, holds_front: bool) -> [Option<Raise>; 2] {
    let topmost = Raise {
        insert_after: HWND_TOPMOST,
        flags: SWP_NOACTIVATE | SWP_SHOWWINDOW,
    };

    if pinned && !holds_front {
        [
            Some(topmost),
            Some(Raise {
                insert_after: HWND_NOTOPMOST,
                flags: SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            }),
        ]
    } else {
        [Some(topmost), None]
    }
}

#[cfg(test)]
mod tests {
    use super::{the_window_takes_the_area, Area};

    /// `the_window_takes_the_area`: client `(2461, 615)` vs band `353x1410` -> true (window takes
    /// the box); client already `353x1410` on a box that only moved in `x` -> false; `None` client
    /// (first box) -> true.
    #[test]
    fn a_client_of_another_size_is_the_window_s_box() {
        let band = Area {
            x: 1589,
            y: 194,
            width: 353,
            height: 1410,
        };
        assert!(the_window_takes_the_area(Some((2461, 615)), band));

        let moved = Area { x: 12, ..band };
        assert!(!the_window_takes_the_area(Some((353, 1410)), moved));

        assert!(the_window_takes_the_area(None, band));
    }
}
