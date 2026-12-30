use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU32, AtomicU64, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};

use once_cell::sync::Lazy;
use webview2_com::Microsoft::Web::WebView2::Win32::GetAvailableCoreWebView2BrowserVersionString;
use windows::core::{w, PCWSTR, PWSTR};
use windows::Win32::Foundation::{LPARAM, WPARAM};
use windows::Win32::System::Com::CoTaskMemFree;
use windows::Win32::UI::WindowsAndMessaging::{PostThreadMessageW, WM_APP};

use super::engine::Engine;

use crate::config::config::TransparentBackground;
use crate::formats::font_formats;
use crate::formats::text_formats;
use crate::readers::svg_preview;
use crate::CONFIG;

/// Window class of the engine's host window; registered with
/// `src/engines/webview_preview/environment.rs::window_proc`.
/// CONTRACT: `WM_MOUSEACTIVATE` is answered by `mouse_activate_answers(RUNNING_DOCUMENT)`:
/// a running page may activate on click, a looked-at document/specimen stays `MA_NOACTIVATE`.
pub(super) const WEBVIEW_CLASS: PCWSTR = w!("RustHoverPreviewWebView");

/// WebView2 browser arguments for this engine (`Host::create` ->
/// `src/engines/webview_host.rs::create_environment_and_new_browsers`; an elevated run
/// appends `--no-sandbox` in `create_environment`).
/// CONTRACT: `--host-resolver-rules="MAP * ~NOTFOUND"` maps every host to not-found (links a
/// page keeps fetch nothing); `--hide-scrollbars`; `--disk-cache-size=33554432` caps the
/// profile disk cache at 32 MiB. Quoted values keep the space-bearing argument intact.
pub(super) const BROWSER_ARGUMENTS: &str =
    "--host-resolver-rules=\"MAP * ~NOTFOUND\" --hide-scrollbars --disk-cache-size=33554432";

/// Engine startup and navigation costs recorded for probes.
/// UNIT: milliseconds; `environment_ms` and `controller_ms` from `Host::create`,
/// `navigate_ms` from `Host::show`.
#[derive(Clone, Copy, Debug, Default)]
pub(crate) struct Timings {
    pub(crate) environment_ms: u64,
    pub(crate) controller_ms: u64,
    pub(crate) navigate_ms: u64,
}

/// Latest `Timings` written by the engine thread; test probes read it via `last_timings`.
pub(super) static LAST_TIMINGS: Lazy<Mutex<Timings>> = Lazy::new(|| Mutex::new(Timings::default()));

/// Installed WebView2 runtime version, resolved once by `runtime_version`.
/// CONTRACT: `Some(version)` iff the runtime is installed; `is_available` and `can_draw`
/// read it.
static RUNTIME: Lazy<Option<String>> = Lazy::new(runtime_version);

/// Whether the engine window is on screen; alias of the seam's cross-process fact
/// `crate::app::seam::ENGINE_SHOWING`.
/// WHY seam fact: the browser/window live in the viewer process while the tray reads the
/// bool for the Explorer hook's stalled-preview sweep
/// (`src/shell/explorer_hook/probe_trace.rs::end_engines_of_a_stalled_preview` via
/// `is_showing`) and `src/app/updates.rs::the_app_is_idle_with`. Written by `publish` (and
/// `hide` via `publish(None)`) and the test stand-ins; the engine thread also reads it
/// directly (5 ms poll while showing; idle reaping skipped while showing).
pub(super) use crate::app::seam::ENGINE_SHOWING as SHOWING;

/// Whether the shown document is a running page (HTML handed to the browser as a page), and
/// so may activate: set to `page_runs(path)` by `Host::show` on the engine thread.
/// Read by `window_proc` (`WM_MOUSEACTIVATE` -> `mouse_activate_answers`) and
/// `the_shown_page_runs`; atomic because the latter is read from paint and a pin's band check
/// without the engine lock. Not cleared on hide/close (`the_shown_page_runs` ANDs with
/// `SHOWING`); the next `Host::show` overwrites it.
pub(super) static RUNNING_DOCUMENT: AtomicBool = AtomicBool::new(false);

/// Engine window box while on screen, screen coordinates `(left, top, right, bottom)` px;
/// `None` when nothing is shown. Written by `publish`/`publish_rect` (`Host::place`), read by
/// `screen_rect`.
static SHOWING_RECT: Lazy<Mutex<Option<ScreenRect>>> = Lazy::new(|| Mutex::new(None));

/// Screen-space rectangle `(left, top, right, bottom)` in pixels.
type ScreenRect = (i32, i32, i32, i32);

/// Engine command sender and thread handle once started (`pages::show` starts it and
/// `pages::close_the_engine` takes it on shutdown/release); `None` before the first show or
/// after a dead sender.
pub(super) static ENGINE: Lazy<Mutex<Option<Engine>>> = Lazy::new(|| Mutex::new(None));

/// Engine window box in screen pixels: `x`/`y` top-left, `width`/`height`.
pub(crate) use crate::engines::webview_host::Area;

/// Newest document the preview loop wants drawn: one cell (not a queue) holding path,
/// backdrop, box and generation. Every `src/engines/webview_preview/pages.rs::show`
/// replaces it; the engine thread takes only the newest, so a pointer crossing a folder
/// skips intermediate files.
/// INVARIANT: `pages::show` reuses a generation only when path and background both match the
/// held want; a changed backdrop is a new generation and a new navigation. A moved box for
/// the same document updates `Wanted::area` in place (`pages::wanted_here`).
/// GOTCHA: background is part of the want identity, not only the path.
pub(super) static WANTED: Lazy<Mutex<Option<Wanted>>> = Lazy::new(|| Mutex::new(None));

/// Generation of the newest want (`0` before any show), bumped by a new document/backdrop in
/// `pages::show`, by `pages::hide` and by `pages::close_the_engine`.
/// CONTRACT: `is_wanted(generation)` is an atomic load; `Command::Show` and
/// `src/engines/webview_preview/host.rs::wait_for_navigation` drop/supersede a stale
/// generation. Must stay lock-free because the engine thread polls it while pumping browser
/// messages.
pub(super) static WANTED_GENERATION: AtomicU64 = AtomicU64::new(0);

/// Newest box for a document the engine is already holding (pin drag/resize/maximize): one
/// cell replaced by each `pages::ask_place`, so only the latest box is carried out. Separate
/// from `WANTED`: a want names a document + backdrop and survives box moves; this is the same
/// document in another box and is published far more often.
/// `pages::place`/`ask_place` publish it; `take_placement` hands it to `Host::place`.
pub(super) static PLACED: Lazy<Mutex<Option<Placement>>> = Lazy::new(|| Mutex::new(None));

/// Bound on outstanding placements: `true` while one `Command::Place` is queued or being
/// served. `pages::ask_place` publishes the box into `PLACED` first, then swaps this to `true`
/// and returns if it was already set, keeping at most one placement command in flight during
/// a drag.
/// GOTCHA: must be cleared whenever the outstanding box is taken (`take_placement`), dropped
/// (`drop_placement`) or its send fails (`pages::ask_place`); left `true` it freezes all later
/// placements. One command per pass and an animating page's busy compositor are why a queue
/// would back up into a hung engine (`src/engines/webview_preview/host.rs::NAVIGATION_TIMEOUT`,
/// `Host::is_hung`).
pub(super) static PLACE_ASKED: AtomicBool = AtomicBool::new(false);

/// One box for a held document to move to: `path` must match both the held document and the
/// current want (`src/engines/webview_preview/engine.rs::carry_out_placement`), `area` is the
/// new box, and a `background` differing from `Host.current` turns it into a page rewrite via
/// `Host::show` rather than a move via `Host::place` (`Host::needs_page`).
#[derive(Clone)]
pub(super) struct Placement {
    pub(super) path: PathBuf,
    pub(super) background: TransparentBackground,
    pub(super) area: Area,
}

/// Take the newest `Placement` for the engine thread and release `PLACE_ASKED`. Both happen
/// together because a placement flag left owed with no box behind it freezes moves (see
/// `PLACE_ASKED`).
/// ORDER: clear `PLACE_ASKED` before reading `PLACED`, so a concurrent `ask_place` that
/// publishes after the clear re-arms the flag and sends its own `Command::Place`.
pub(super) fn take_placement() -> Option<Placement> {
    PLACE_ASKED.store(false, Ordering::Release);

    PLACED.lock().ok().and_then(|mut placed| placed.take())
}

/// Discard a published placement and release `PLACE_ASKED`. Called by `Host::hide` (window
/// off screen), `engine_thread` start (fresh engine thread), `pages::close_the_engine`
/// (shutdown/release) and tests. Without it a stale box could be applied to a later window,
/// and a stuck `true` flag would freeze later placements.
pub(super) fn drop_placement() {
    PLACE_ASKED.store(false, Ordering::Release);

    if let Ok(mut placed) = PLACED.lock() {
        *placed = None;
    }
}

/// Engine thread id (`GetCurrentThreadId`), stored on start and cleared to `0` on exit.
/// `wake_engine_thread` posts `ENGINE_WAKE` to it (`PostThreadMessageW`) to break a
/// `GetMessageW` wait in `src/engines/webview_host.rs::pump_until` during navigation/suspend.
pub(super) static ENGINE_THREAD: AtomicU32 = AtomicU32::new(0);

/// Thread-directed wake message (`WM_APP`) posted by `wake_engine_thread`. It has no window:
/// `pump_until`'s `GetMessageW`/`DispatchMessageW` consumes it as a no-op and the wait's
/// probe re-runs.
const ENGINE_WAKE: u32 = WM_APP;

/// Post `ENGINE_WAKE` to the engine thread if it has one; no-op while `ENGINE_THREAD == 0`.
/// Needed when a want is published or hidden while the thread is blocked in a navigation wait
/// (`wait_for_navigation` -> `pump_until` in `GetMessageW`): `is_wanted` is only rechecked
/// when that wait wakes. The post queues, so it is not lost if the thread is between messages.
/// GOTCHA: `PostThreadMessageW` wakes only the `GetMessageW` pump, not the `Engine` channel
/// `recv` the thread sleeps in when idle; callers send a `Command` for that.
pub(super) fn wake_engine_thread() {
    let thread = ENGINE_THREAD.load(Ordering::Acquire);

    if thread != 0 {
        unsafe {
            let _ = PostThreadMessageW(thread, ENGINE_WAKE, WPARAM(0), LPARAM(0));
        }
    }
}

/// File of the document the engine window is showing (`Some` after `Host::show` lands,
/// cleared by `Host::hide`/`Drop` via `publish(None)`), kept until the window comes down.
///
/// The preview loop's tick hides its own hover window (when not pinned) whenever
/// `showing_path()` is `Some`, but ends a pending hover wait only when the shown path equals
/// the pending hover's path (`src/ui/preview_window/event_loop.rs`). Without that check a
/// page landing for an already left hover ended the current wait and put the old file on
/// screen.
static SHOWN: Lazy<Mutex<Option<PathBuf>>> = Lazy::new(|| Mutex::new(None));

/// Alias of the seam's cross-process `crate::app::seam::ENGINE_HWND` (raw HWND as `isize`,
/// `0` when none). Written by `Host::create`/`close`/`Drop` in `host.rs`; read via
/// `showing_hwnd`.
/// WHY seam fact: the window belongs to the browser/viewer process; a local copy would read
/// `0` in the tray (key hook compares it in
/// `src/shell/explorer_hook/window_state.rs::engine_owns_the_keyboard`; hit tests in
/// `src/ui/preview_window/pin_drag.rs::engine_window_is_at`).
pub(super) use crate::app::seam::ENGINE_HWND as HOST_HWND;

/// Browser process id owned by the engine's host (`0` when no host); the first pid from
/// `create_environment_and_new_browsers` in `Host::create`, cleared in `Host::close`/`Drop`.
/// Read via `browser_pid` by `src/ui/preview_window/pin_drag.rs::engine_window_is_at`: a page
/// window that is neither `HOST_HWND` nor a child of it still belongs to the page when its
/// process is this pid (`the_engines_window`).
pub(super) static BROWSER_PID: AtomicU32 = AtomicU32::new(0);

/// One want as stored in `WANTED`: generation, document path, backdrop and box at publication.
#[derive(Clone)]
pub(super) struct Wanted {
    pub(super) generation: u64,
    pub(super) path: PathBuf,
    pub(super) background: TransparentBackground,
    pub(super) area: Area,
}

/// Snapshot of `WANTED` (clone); `None` when no want is published or the lock is poisoned.
pub(super) fn wanted() -> Option<Wanted> {
    WANTED.lock().ok().and_then(|wanted| wanted.clone())
}

/// Whether `generation` is still the newest want (`WANTED_GENERATION` load, Acquire).
pub(super) fn is_wanted(generation: u64) -> bool {
    WANTED_GENERATION.load(Ordering::Acquire) == generation
}

/// Area of `WANTED` when its generation is still `generation`; used after a navigation lands
/// (`Host::show`) so the window goes to the latest box for that want, not the initial one.
pub(super) fn wanted_area(generation: u64) -> Option<Area> {
    WANTED
        .lock()
        .ok()
        .and_then(|wanted| {
            wanted
                .as_ref()
                .map(|wanted| (wanted.generation, wanted.area))
        })
        .filter(|(wanted, _)| *wanted == generation)
        .map(|(_, area)| area)
}

/// Installed WebView2 runtime version string from
/// `GetAvailableCoreWebView2BrowserVersionString`, or `None` when the runtime is not
/// installed (or the string conversion fails). Cached by `RUNTIME`.
/// CONTRACT: a successful call may return a null version pointer (runtime absent); the
/// `CoTaskMem` buffer is freed on every success path, null included.
pub(crate) fn runtime_version() -> Option<String> {
    unsafe {
        let mut version = PWSTR::null();
        GetAvailableCoreWebView2BrowserVersionString(PCWSTR::null(), &mut version).ok()?;

        // A null string means the runtime is not installed; the `CoTaskMem` buffer is freed
        // even when null (`CoTaskMemFree(NULL)` is a no-op).
        let text = if version.is_null() {
            None
        } else {
            version.to_string().ok()
        };
        CoTaskMemFree(Some(version.0 as *const _));

        text
    }
}

/// Whether the WebView2 runtime is installed (cached `RUNTIME` is `Some`).
pub(crate) fn is_available() -> bool {
    RUNTIME.is_some()
}

/// Whether the engine window is on screen (`SHOWING` load, Acquire).
pub(crate) fn is_showing() -> bool {
    SHOWING.load(Ordering::Acquire)
}

/// Whether the shown document is a running page: `SHOWING && RUNNING_DOCUMENT`.
/// Read by paint (`src/ui/preview_window/paint.rs::a_pages_band_is_hit_testable`) and
/// `src/ui/preview_window/pin_lifecycle.rs::a_running_page_holds_the_band`. The paint caller
/// must not take the engine/config lock, hence two atomics.
pub(crate) fn the_shown_page_runs() -> bool {
    SHOWING.load(Ordering::Acquire) && RUNNING_DOCUMENT.load(Ordering::Acquire)
}

/// Test-only stand-in for `the_shown_page_runs`: sets `SHOWING` and `RUNNING_DOCUMENT` to
/// `runs`. Used by pin-band tests in
/// `src/ui/preview_window/tests/pin_bubble_space.rs`; callers leave `false` behind.
#[cfg(test)]
pub(crate) fn stand_the_shown_page_in(runs: bool) {
    SHOWING.store(runs, Ordering::Release);
    RUNNING_DOCUMENT.store(runs, Ordering::Release);
}

/// Test-only stand-in for `showing_path` + `is_showing`: sets `SHOWN` to `path` and `SHOWING`
/// to `path.is_some()` without an engine. Used by
/// `src/ui/preview_window/tests/pin_page_raised.rs`; `None` is the no-page state callers leave
/// behind.
#[cfg(test)]
pub(crate) fn stand_the_shown_document_in(path: Option<&Path>) {
    if let Ok(mut shown) = SHOWN.lock() {
        *shown = path.map(Path::to_path_buf);
    }
    SHOWING.store(path.is_some(), Ordering::Release);
}

/// Engine window box in screen px `(left, top, right, bottom)` when on screen, else `None`
/// (`SHOWING_RECT`).
/// Read by `src/ui/preview_window/requests.rs::preview_screen_rect` (published each tick as
/// `PREVIEW_SCREEN_RECT` for the hook's pointer hold): an engine-drawn document has its own
/// window rather than this app's hover window.
pub(crate) fn screen_rect() -> Option<ScreenRect> {
    SHOWING_RECT.lock().ok().and_then(|rect| *rect)
}

/// File the engine window is currently showing (`SHOWN` clone), or `None` when nothing is
/// shown or the lock is poisoned.
/// Read by the preview loop to match a landing to its pending hover
/// (`src/ui/preview_window/event_loop.rs`), by
/// `src/ui/preview_window/pin_lifecycle.rs::the_pins_page_is_on_the_screen`, by
/// `src/ui/preview_window/pin_drag.rs`, and for the loop's `ENGINE_PAGE_RUNS` publication.
pub(crate) fn showing_path() -> Option<PathBuf> {
    SHOWN.lock().ok().and_then(|shown| shown.clone())
}

/// Browser process id of the engine's host, or `0` when no host is running (`BROWSER_PID`).
/// Read by `src/ui/preview_window/pin_drag.rs::engine_window_is_at` for browser-owned windows
/// outside the host's HWND tree.
pub(crate) fn browser_pid() -> u32 {
    BROWSER_PID.load(Ordering::Acquire)
}

/// Engine host window handle as raw `isize`, or `0` when none (`HOST_HWND`).
/// Hit tests compare it with the window under the pointer and its children
/// (`src/ui/preview_window/pin_drag.rs::engine_window_is_at`).
pub(crate) fn showing_hwnd() -> isize {
    HOST_HWND.load(Ordering::Acquire)
}

/// Publish the shown document and its box (`Some((path, area))`) or nothing (`None`): writes
/// `SHOWN`, `SHOWING` and `SHOWING_RECT` (`publish_rect`). `Host::hide`/`Drop` call
/// `publish(None)` as the window comes down.
/// ORDER: `SHOWN` -> `SHOWING` -> rect; `None` clears in the same order.
/// GOTCHA: the three are not one atomic word; `is_showing` is the gate and `showing_path`/
/// `screen_rect` are read separately.
pub(super) fn publish(shown: Option<(PathBuf, Area)>) {
    if let Ok(mut path) = SHOWN.lock() {
        *path = shown.as_ref().map(|(path, _)| path.clone());
    }

    SHOWING.store(shown.is_some(), Ordering::Release);

    publish_rect(shown.map(|(_, area)| area));
}

/// Publish only the window box (`None` clears it): `SHOWING_RECT` =
/// `(x, y, x + width, y + height)`. Called by `publish` and by `Host::place` after a move
/// (`SHOWN`/`SHOWING` stay).
pub(super) fn publish_rect(area: Option<Area>) {
    if let Ok(mut rect) = SHOWING_RECT.lock() {
        *rect = area.map(|area| (area.x, area.y, area.x + area.width, area.y + area.height));
    }
}

/// Last recorded `Timings` (copy), or `Timings::default()` if the lock is poisoned.
/// Test-only probe accessor (`src/engines/webview_preview/tests.rs::webview_probe`).
#[cfg(test)]
pub(crate) fn last_timings() -> Timings {
    LAST_TIMINGS
        .lock()
        .map(|timings| *timings)
        .unwrap_or_default()
}

/// Whether `path` is a file the engine draws right now: `can_draw()` (runtime installed and
/// not in failure standdown) && (SVG document || font file || `page_runs`).
/// CONTRACT: HTML counts only while `render_html` is on (`page_runs`). With no runtime or in
/// standdown `draws` is false for all three; HTML then falls to the text preview in
/// `src/ui/preview_window/load_dispatch.rs::load_media_of_kind`, while SVG/font render nothing
/// (`src/ui/preview_window/engine_render.rs::engine_kind_of`).
pub(crate) fn draws(path: &Path) -> bool {
    can_draw()
        && (svg_preview::is_svg_file(path) || font_formats::is_font_file(path) || page_runs(path))
}

/// Whether `path` is an HTML page the engine runs as a page (scripts enabled, wrapper iframe)
/// rather than drawing as an image: `renders_html() && text_formats::is_html_extension(path)`.
/// CONTRACT: only `htm`/`html` (case-insensitive, `src/formats/text_formats.rs::is_html_extension`)
/// and only while `render_html` is on; no runtime/machine check (`can_draw`/`draws` own that).
/// WHY run: a scripted/WebGL page is blank without scripts; `pages::html_page` wraps it in an
/// own-origin iframe with `allow-same-origin allow-scripts` and no top navigation, and
/// `Host::navigate` calls `environment::set_scripts(webview, page_runs(path))` before
/// navigating. The wrapper is a separate file from the document, so pages are separate
/// origins and the document cannot reach the wrapper.
pub(crate) fn page_runs(path: &Path) -> bool {
    page_runs_under(renders_html(), path)
}

/// Name+switch half of `page_runs`: `renders_html && is_html_extension(path)`.
/// WHY argument: lets the name rule be asked without `CONFIG`'s lock (`renders_html`), so a
/// test or caller already holding `CONFIG` cannot deadlock on it
/// (`src/engines/webview_preview/tests.rs`).
pub(super) fn page_runs_under(renders_html: bool, path: &Path) -> bool {
    renders_html && text_formats::is_html_extension(path)
}

/// Whether `render_html` asks for HTML pages to run as pages rather than as text markup
/// (`src/config/config/app_config.rs::AppConfig::render_html`, default `false`); false on a
/// poisoned `CONFIG` lock.
pub(super) fn renders_html() -> bool {
    CONFIG
        .lock()
        .map(|config| config.render_html)
        .unwrap_or(false)
}

/// Whether the engine still owes `path`: not in failure standdown (`is_failing`) and
/// `WANTED.path == path`.
/// CONTRACT: owed is the want, not the drawn page; `showing_hwnd()` can still be 0 while the
/// browser starts (`is_behind` checks both).
pub(super) fn owed(path: &Path) -> bool {
    !is_failing() && wanted().is_some_and(|wanted| wanted.path == path)
}

/// Whether the engine still stands behind `path`: not in failure standdown and either the
/// host window exists (`showing_hwnd != 0`, even hidden) or `owed(path)`.
/// Read by `src/ui/preview_window/pin_lifecycle.rs::pin_media_is_alive` for `EngineSvg`/
/// `EngineFont`: a browser still starting has no window yet, so a window-only check would
/// close the pin on its first document.
pub(crate) fn is_behind(path: &Path) -> bool {
    !is_failing() && (showing_hwnd() != 0 || owed(path))
}

/// Whether the engine can draw anything at all: runtime installed (`is_available`) and not
/// in `ENGINE_RETRY_AFTER` failure standdown (`!is_failing`).
/// Read by layout (`src/ui/preview_window/dimensions.rs`) before measuring SVG/font boxes;
/// false means no box and no hover for them.
pub(crate) fn can_draw() -> bool {
    is_available() && !is_failing()
}

/// How long a failed engine start stands the engine down: `is_failing()` is true for this
/// long after `note_failure` (60 s) unless `note_engine_up` clears the stamp first.
/// WHY: `Host::create` can fail (window creation, environment, controller retries within
/// `HOST_CREATION_TIMEOUT`, `CoreWebView2`); without a cooldown every hover would retry the
/// same failing start. While failing, `draws`/`can_draw` answer false (HTML stays text).
const ENGINE_RETRY_AFTER: Duration = Duration::from_secs(60);

/// Instant of the last `note_failure` (cleared by `note_engine_up`); `is_failing` compares
/// `elapsed() < ENGINE_RETRY_AFTER`.
static ENGINE_FAILED_AT: Lazy<Mutex<Option<Instant>>> = Lazy::new(|| Mutex::new(None));

/// One-shot failure signal for the preview loop (`take_failure_notice` swaps it false).
/// Set by `note_failure` (engine stood down) and `note_document_failed` (single document
/// failed); sticky until consumed.
static FAILURE_NOTICE: AtomicBool = AtomicBool::new(false);

/// Take and clear the failure notice (`FAILURE_NOTICE` swap, AcqRel): true if `note_failure`
/// or `note_document_failed` ran since the last take.
/// Read once per tick in `src/ui/preview_window/event_loop.rs`: ends the hover wait (this app
/// draws no document itself) or closes a pin whose engine kind is not showing.
pub(crate) fn take_failure_notice() -> bool {
    FAILURE_NOTICE.swap(false, Ordering::AcqRel)
}

/// True while `ENGINE_FAILED_AT` is within `ENGINE_RETRY_AFTER`; false when clear or the lock
/// is poisoned.
fn is_failing() -> bool {
    ENGINE_FAILED_AT
        .lock()
        .ok()
        .and_then(|failed| *failed)
        .is_some_and(|failed| failed.elapsed() < ENGINE_RETRY_AFTER)
}

/// Record that the engine could not be started (`Host::create` returned `None`): stamps
/// `ENGINE_FAILED_AT = now`, standing the engine down for `ENGINE_RETRY_AFTER`, and sets
/// `FAILURE_NOTICE` so the preview loop ends the waiting hover.
pub(super) fn note_failure() {
    if let Ok(mut failed) = ENGINE_FAILED_AT.lock() {
        *failed = Some(Instant::now());
    }

    FAILURE_NOTICE.store(true, Ordering::Release);
}

/// Record one document failure without standing the engine down: sets `FAILURE_NOTICE`.
/// Called from `Host::show` (`Arrival::Failed`/`TimedOut`) and `pages::show` failure paths
/// (not drawable, poisoned `WANTED`/`ENGINE` lock, dead sender); `TimedOut` also marks the
/// host hung, which the engine thread closes. The next document still tries the engine.
pub(super) fn note_document_failed() {
    FAILURE_NOTICE.store(true, Ordering::Release);
}

/// Clear the engine failure standdown: a host was created (`engine.rs` after `Host::create`
/// returned `Some`). Does not touch `FAILURE_NOTICE`.
pub(super) fn note_engine_up() {
    if let Ok(mut failed) = ENGINE_FAILED_AT.lock() {
        *failed = None;
    }
}
