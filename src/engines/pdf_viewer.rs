//! Pinned-document Chromium viewer: a WebView2 PDF view hosted in the pin's band (Full Mode pins).
//!
//! Hover PDFs stay on the page-one raster road (`src/readers/pdf_preview.rs`). A pin standing in
//! Full Mode hands its band to Chromium's viewer pointed at the file (or its cached whole-document
//! PDF, `viewer_pdf_for`), so pages, continuous scroll, zoom, thumbnails, search and selection are
//! Chromium's; a Preview Mode pin is not this module's and keeps the single raster page. See
//! ARCHITECTURE.md, "The two PDF roads".
//!
//! Shape: one viewer thread; one shared WebView2 environment at a time (kept warm per
//! `webview_pdf_idle`); one controller + owned popup HWND per viewer.
//! INVARIANT: WebView2 requires the thread that created a controller to keep pumping its messages,
//! so every controller call runs on that thread and the app talks to this module, not a controller.
//! The viewer window is a plain `WS_POPUP` (no layered surface or alpha), owned by the pin HWND
//! (`Some(owner_window)` in `Host::create`): it stands above the pin, hides/minimizes with it, and
//! needs no placement road beyond the pin's content band.
//!
//! Nothing here uses the hover engine's state: `SHOWING`, `ENGINE_HWND`, `SHOWING_RECT`
//! (`src/engines/webview_preview/api.rs`) and `webview_idle` describe the one hover page. A PDF
//! pin has its own ask list (`ASKED`) and keep time `webview_pdf_idle` (tray
//! `Engine → WebView2 PDF TTL`). Closing the last viewer closes its controller and HWND
//! (`Host::close`); the environment stays warm until `warm_expired` says the TTL elapsed, so the
//! next Full Mode pin skips the browser start while it is still kept.
//!
//! A viewer that never arrives shows nothing: the host window starts hidden (no `WS_VISIBLE` in
//! `create_host_window`) and is revealed only when `NavigationCompleted` reports success AND a
//! placement box has been recorded since creation (`Life::navigated` with
//! `PlacementSync::placed`). A refused engine/navigation closes the viewer and leaves the pin's
//! frame standing (`src/ui/preview_window/paint.rs::the_document_holds_the_band`); no page-one
//! raster is composed for a Full Mode pin whose media is `MediaType::Pdf`
//! (`src/ui/preview_window/media_data.rs::a_documents_media`).
//!
//! Reveal requires a box published since the ask: the ask's `area` is the band at pick time, so
//! if the pin moves while `Arriving`, the newest box must be recorded or the viewer would reveal
//! at its creation box beside the pin. `is_arriving_for` makes the preview loop republish a box
//! every tick while a viewer is arriving.
//!
//! One pin holds one document. A walk between two Chromium-drawable documents in one pin normally
//! navigates the standing browser (`Host::navigates_to`; kept only when `Seat::a_walk_keeps_it` /
//! `a_walk_between_documents_keeps_the_viewer` agree: same owner, different path, `Life::Shown`,
//! `chromium_draws` both sides in the pin's `full` mode); the old page stays up until commit. Any
//! other step closes the standing host first (`Seat::replaced_by`) and creates a new viewer, so
//! two viewers never stand in one band.
//!
//! Caret/wheel: the viewer is not the keyboard window until `Host::take_the_caret` asks the
//! controller for focus (`MoveFocus(PROGRAMMATIC)`) at reveal and resume, gated by
//! `pdf_autofocus` (`Document → Pin Mode → Get Focused`); with that focus the page owns wheel,
//! `Ctrl` zoom, arrows and `Ctrl+F`. The wheel seam posts notches over a viewer directly to
//! Chromium's child under the point (`src/shell/wheel_input.rs::wheel_hook_proc` ->
//! `the_window_under` -> `post_a_notch`) and swallows them; a PDF pin publishes no zoom region
//! (`pin.zoom` is `None`; `is_zoomable_picture` is false for `MediaType::Pdf`).
//!
//! Two windows, one box, one frame: placement boxes travel in per-pin cells (`PLACED_BOXES`), not
//! one command per pointer move, and a pin whose viewer is up waits for the take-up (`place` ->
//! `wait_for_the_take`) so pin and viewer move in one frame. Repaint: the viewer thread learns a
//! page revealed/suspended/resumed or a list change and raises `BAND_REPAINT_OWED`; the preview
//! loop's thread spends it (`take_the_band_repaint`) and repaints the frame around the document.

use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::mpsc::{self, Receiver, RecvTimeoutError, Sender};
use std::sync::{Condvar, Mutex};
use std::time::{Duration, Instant};

use once_cell::sync::Lazy;
use webview2_com::Microsoft::Web::WebView2::Win32::{
    ICoreWebView2, ICoreWebView2Environment, ICoreWebView2NavigationCompletedEventHandler,
    ICoreWebView2_3, COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC,
};
use webview2_com::TrySuspendCompletedHandler;
use windows::core::{w, Interface, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, POINT, WPARAM};
use windows::Win32::System::WinRT::EventRegistrationToken;
use windows::Win32::UI::WindowsAndMessaging::{
    DefWindowProcW, DestroyWindow, GetAncestor, GetClassNameW, GetForegroundWindow, IsIconic,
    IsWindowVisible, PostMessageW, SetForegroundWindow, SetWindowPos, WindowFromPoint, GA_ROOT,
    HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER,
    WHEEL_DELTA, WINDOW_EX_STYLE,
};

use crate::app::engine_processes;
use crate::config::config::{EngineIdle, OfficeEngine, PreviewType};
use crate::engines::webview_host::{
    self, create_controller, create_environment_and_new_browsers, file_url, pump_messages,
    pump_until, register_navigation_completed, wide, Area, PlacementSync, RevealState as Life,
    RevealStep as Step, StaApartment, WebView2Host,
};
use crate::engines::webview_preview::trace;
use crate::formats::{calibre_formats, libre_formats, office_formats};
use crate::readers::office_preview;

/// Window class for every viewer popup (`register_class` -> `webview_host::register_host_class`
/// with `window_proc`). Hook-side checks (`class_is_the_viewers`, called by `the_window_under`
/// and `a_documents_window`) answer from the class name with one `GetClassNameW` on the root
/// (`GA_ROOT`), because the keyboard/wheel hooks may take no lock.
const VIEWER_CLASS: PCWSTR = w!("RhpPdfViewer");

/// Chromium arguments for the pin viewer: block all host resolution (a PDF may reference remote
/// resources; this app reads only the local file) and cap the disk cache at 32 MiB
/// (`--disk-cache-size=33554432`) so a kept viewer's profile stays bounded.
/// CONTRACT: omits the hover engine's `--hide-scrollbars` (a document needs its scrollbar);
/// elevated runs append `--no-sandbox` in `webview_host::create_environment`.
/// XREF: hover args `src/engines/webview_preview/api.rs::BROWSER_ARGUMENTS`.
const BROWSER_ARGUMENTS: &str =
    "--host-resolver-rules=\"MAP * ~NOTFOUND\" --disk-cache-size=33554432";

/// Placement trace gate: on iff `RHP_PDF_TRACE` is set in the environment (`Lazy<bool>`).
///
/// `note` writes the timeline of one carried pin: the ask (`place`), the pass take-up
/// (`viewer_thread`), and `Host::place`'s `SetWindowPos`/bounds timings. Stamp is wall-clock
/// epoch milliseconds (`SystemTime::now()` since UNIX_EPOCH) written to
/// `<temp>/rhp-pdf-trace.log`; GOTCHA: `src/ui/preview_window/pin_trace.rs::write` stamps
/// `<epoch_secs>.<ms>` (seconds), so the two logs share a clock but not a numeric scale.
///
/// Nothing is written unless the variable is set; a run with it unset pays one `Lazy` deref per
/// `note` call.
static TRACING: Lazy<bool> = Lazy::new(|| std::env::var_os("RHP_PDF_TRACE").is_some());

/// Append `<epoch_ms:.3> <message>` to `<temp>/rhp-pdf-trace.log`; no-op unless `TRACING`.
fn note(message: &str) {
    if !*TRACING {
        return;
    }

    let now = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|since| since.as_secs_f64() * 1000.0)
        .unwrap_or(0.0);

    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(std::env::temp_dir().join("rhp-pdf-trace.log"))
    {
        use std::io::Write;
        let _ = writeln!(file, "{now:.3} {message}");
    }
}

/// Navigation deadline: bounds environment/controller creation (`viewer_thread`, `Host::create`)
/// and how long a viewer may stay `Arriving` before `Host::settle` closes it as a navigation that
/// will not arrive; reset on every `Host::navigates_to`.
const NAVIGATION_TIMEOUT: Duration = Duration::from_secs(15);

/// Poll interval for the viewer thread while any host is not `Life::Suspended` (`Arriving` or
/// `Shown`): WebView2 requires the creating thread to keep pumping messages, and an on-screen
/// document scrolling/drawing is pumped at this cadence (5 ms).
const VIEWER_POLL: Duration = Duration::from_millis(5);

/// Poll interval for the viewer thread when all hosts are `Life::Suspended` (hidden/minimized,
/// drawing nothing): 4 wakeups/s instead of 200/s at `VIEWER_POLL`; `Place`, `Open`, `Wake` and the
/// other commands wake `recv_timeout` sooner. Backoff, not a spin.
const HIDDEN_VIEWER_POLL: Duration = Duration::from_millis(250);

/// Timeout for the browser's `TrySuspend` answer before the viewer treats it as unanswered
/// (same 250 ms bound as the hover engine, `src/engines/webview_preview/host.rs::SUSPEND_TIMEOUT`).
const SUSPEND_TIMEOUT: Duration = Duration::from_millis(250);

/// Owners (`isize` HWND) whose viewer is up: `Life::is_up()` = `Shown | Suspended`.
///
/// A set, not a flag: one pin's live viewer says nothing about another pin's band. Read through
/// `is_up_for` (gated by `ANY_VIEWER_UP`) and written by `publish_the_live_owners` once a pass
/// and at thread exit.
static LIVE_OWNERS: Lazy<Mutex<Vec<isize>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Fast-path copy of `!LIVE_OWNERS.is_empty()`: false lets `is_up_for`/paint/input paths on a
/// desktop with no viewer answer without locking. Published after the list with `Release`;
/// `is_up_for` loads it with `Acquire` before locking.
static ANY_VIEWER_UP: AtomicBool = AtomicBool::new(false);

/// Owners whose viewer is still `Life::Arriving`; read via `is_arriving_for`, published after
/// `LIVE_OWNERS` in the same `viewer_thread` pass (`publish_the_arriving_owners`).
static ARRIVING_OWNERS: Lazy<Mutex<Vec<isize>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Fast-path copy of `!ARRIVING_OWNERS.is_empty()`: a pin with no pending arrival pays one atomic
/// read instead of locking `ARRIVING_OWNERS`.
static ANY_VIEWER_ARRIVING: AtomicBool = AtomicBool::new(false);

/// Set when what stands in a pinned document's band changed (viewer revealed/suspended/resumed,
/// live or arriving list changed): the preview loop's thread spends it via `take_the_band_repaint`
/// and repaints the pin frame.
static BAND_REPAINT_OWED: AtomicBool = AtomicBool::new(false);

/// `(owner, area)` boxes `Life::Shown` hosts stand at, published each pass after `Host::settle`
/// from `the_boxes_the_viewers_stand_at` (hosts' `PlacementSync::area()`).
///
/// Lets `place` skip a repeat box for a viewer already standing at it (`a_viewer_stands_at`);
/// `Arriving`/`Suspended` hosts have no entry, so a returning or revealing pin is placed again.
static STANDING_BOXES: Lazy<Mutex<Vec<(isize, Area)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Viewer thread handle + command sender, created lazily by the first `open`.
/// INVARIANT: the thread lives for the run unless its receiver disconnects (`open`/`release`
/// drop the dead `Engine`); `shutdown` takes and joins it. The WebView2 environment lives inside
/// the thread and is released by `webview_pdf_idle` (`viewer_thread`).
static ENGINE: Lazy<Mutex<Option<Engine>>> = Lazy::new(|| Mutex::new(None));

/// Latch set by `shutdown` before it takes `ENGINE`: a late `open` (checked before and again
/// under the `ENGINE` lock) or queued `Command::Open` refuses to start a thread/browser.
static SHUTTING_DOWN: AtomicBool = AtomicBool::new(false);

fn shutting_down() -> bool {
    SHUTTING_DOWN.load(Ordering::Acquire)
}

/// Test-only: clear `SHUTTING_DOWN` so a test can exercise shutdown and let the latch go.
#[cfg(test)]
pub(super) fn reset_shutdown_latch_for_test() {
    SHUTTING_DOWN.store(false, Ordering::SeqCst);
}

/// Viewer thread's command channel and join handle. Thread owns the environment (kept warm per
/// `webview_pdf_idle`); `shutdown` joins so the browser tree and run profile are reaped with the app.
struct Engine {
    sender: Sender<Command>,
    thread: std::thread::JoinHandle<()>,
}

/// Newest placement box per pin (`(owner, area)`), one cell replaced by `publish_a_box`.
///
/// GOTCHA: one cell per pin, not a queue, and `Command::Place` is only a wake: a drag publishes a
/// box per pointer move, and draining a queue would make the document trail the pin after the hand
/// stops. Cell + `PLACE_ASKED` collapse a thousand publishes into one pass. Drained whole by
/// `take_the_boxes` (which clears `PLACE_ASKED` first); cleared at thread start and on `Release`.
static PLACED_BOXES: Lazy<Mutex<Vec<(isize, Area)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// True while a `Command::Place` wake is in flight or boxes await take-up (`PLACED_BOXES`);
/// `ask_for_a_pass` swaps it false -> true to send one wake, `take_the_boxes` clears it before
/// draining. Cleared on thread start, failed ask, and `Release`.
static PLACE_ASKED: AtomicBool = AtomicBool::new(false);

/// Count of box take-ups (`a_box_was_taken` increments + `notify_all`) and the condvar
/// `wait_for_the_take` waits on.
/// WHY count, not flag: a drag publishes one box per pointer move and each is owed its own
/// take-up; a flag cleared by the previous take would release a pin for a move not yet taken.
static TAKES: Lazy<(Mutex<u64>, Condvar)> = Lazy::new(|| (Mutex::new(0), Condvar::new()));

/// Maximum wait for `wait_for_the_take`: one frame of a 240 Hz display (4.17 ms), never more
/// than a frame at the fastest likely refresh.
/// WHY bounded: the wait runs on the pin/preview-loop thread; a viewer mid-navigation may not
/// reach its pass in time, and a blocked pin would stop answering.
const VIEWER_CATCH_UP: Duration = Duration::from_millis(4);

/// Commands from the app to `viewer_thread`.
enum Command {
    Open {
        path: PathBuf,
        /// Pin HWND as `isize` (`open` rejects `0`): the viewer's owner window (owned popup)
        /// and the band the viewer fills; raw handle because this crosses a thread.
        owner: isize,
        /// Creation box in screen pixels (`Area`). Not the reveal box: reveal waits for a box
        /// recorded since creation (`PlacementSync::placed`), which may equal this area.
        area: Area,
        /// Pin's own document mode at ask time; stored on `Seat.full` so a walk asks the seat
        /// rather than config (`pdf_full_mode` is only where the mode starts).
        full: bool,
    },
    /// Wake the viewer thread to take (`PLACED_BOXES`) up; the box travels in the per-pin cells,
    /// not here. `recv_timeout` returns at once; owner is keyed in the cell.
    Place,
    /// Close this owner's viewer for this exact `(path, owner)` (both resolved keys); another
    /// pin's viewer for the same file is untouched.
    Close { path: PathBuf, owner: isize },
    /// Close every viewer and keep the WebView2 environment warm under `webview_pdf_idle`.
    /// Asked by a pin's end (`src/ui/preview_window/pin_lifecycle.rs::end_pin_state`) and by
    /// `src/ui/preview_window/pin_swap.rs::take_down_pinned_media` when no owner HWND is valid.
    CloseAll,
    /// Close every viewer AND drop the environment/browser PIDs without ending the thread:
    /// resume-from-sleep branch of `src/ui/preview_window/event_loop.rs::run_preview_window`
    /// (hover release already ended this process's browser trees; see `release`).
    Release,
    /// Re-evaluate the kept environment's TTL/away deadline after a config reload
    /// (`src/ui/preview_window/event_loop.rs::apply_config_reload_diff` calls `wake`); the wait is
    /// a deadline, not a poll.
    Wake,
    /// Break `viewer_thread` and join it: app exit (`shutdown`).
    Shutdown,
}

/// Whether `owner` pin has a viewer up: `owner != 0`, `ANY_VIEWER_UP` fast path, then membership
/// in `LIVE_OWNERS` (`Life::is_up()` = `Shown | Suspended`; a hidden suspended viewer counts).
/// CONTRACT: per-pin list membership; another pin's viewer says nothing about this band; no
/// window calls. Callers: `a_placement_is_owed`/`a_move_is_owed`, `place` pairing, press routing
/// (`src/ui/preview_window/pin_input.rs::a_documents_press`), keyboard-return suppression
/// (`src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back` via
/// `src/ui/preview_window/paint.rs::a_documents_band_is_the_viewers`).
pub(crate) fn is_up_for(owner: isize) -> bool {
    if owner == 0 || !ANY_VIEWER_UP.load(Ordering::Acquire) {
        return false;
    }

    LIVE_OWNERS
        .lock()
        .map(|owners| owners.contains(&owner))
        .unwrap_or(false)
}

/// Publish owners with a viewer up (`LIVE_OWNERS`, then `ANY_VIEWER_UP`, then the run fact via
/// `src/app/seam.rs::publish_a_document_viewer_is_up`). Once per `viewer_thread` pass and at exit.
/// ORDER: update `LIVE_OWNERS` under its lock first, then store `ANY_VIEWER_UP` with `Release`
/// (`is_up_for` loads `Acquire` then locks); raise band repaint debt only when the list changed.
fn publish_the_live_owners(owners: Vec<isize>) {
    let any = !owners.is_empty();
    let changed = match LIVE_OWNERS.lock() {
        Ok(mut live) => {
            let changed = *live != owners;
            *live = owners;
            changed
        }
        Err(_) => false,
    };

    ANY_VIEWER_UP.store(any, Ordering::Release);
    // Run-wide copy for other processes' hooks: window classes are desktop-wide, but this
    // process's `ANY_VIEWER_UP` is not; `a_documents_window` reads it via `any_viewer_is_up`.
    // XREF: `src/app/seam.rs::A_DOCUMENT_VIEWER_IS_UP`, `publish_a_document_viewer_is_up`.
    crate::app::seam::publish_a_document_viewer_is_up(any);

    // WHY repaint on list change: the pin's frame around the document is painted by the preview
    // loop (`src/ui/preview_window/paint.rs::the_document_holds_the_band`), while the viewer
    // thread is the one that learns a viewer appeared/was let go of. Raise the debt only when the
    // list changed so a standing viewer does not ask for a repaint every pass.
    if changed {
        the_band_owes_a_repaint();
    }
}

/// Raise `BAND_REPAINT_OWED` and wake the preview loop's thread
/// (`src/app/seam.rs::wake_preview_loop`) so
/// it repaints the pin frame (`src/ui/preview_window/event_loop.rs` spends the debt via
/// `take_the_band_repaint`). Called from `publish_the_live_owners`/`publish_the_arriving_owners`
/// on list change and from `Host::{reveal,suspend,wake}`.
///
/// WHY flag + wake: the viewer thread learns a document stood up or went away; the preview loop
/// thread paints. Without the wake the frame would wait for that loop's next wait/tick.
pub(crate) fn the_band_owes_a_repaint() {
    BAND_REPAINT_OWED.store(true, Ordering::Release);
    crate::app::seam::wake_preview_loop();
}

/// Consume the band repaint debt: `swap(false, AcqRel)`; true once per raised debt. Called by
/// `src/ui/preview_window/event_loop.rs` to trigger a layered re-render of the pin.
pub(crate) fn take_the_band_repaint() -> bool {
    BAND_REPAINT_OWED.swap(false, Ordering::AcqRel)
}

/// Publish owners whose viewer has not arrived yet (`ARRIVING_OWNERS`, then
/// `ANY_VIEWER_ARRIVING`), same pass and order as `publish_the_live_owners`; raises the band
/// repaint debt when the list changed.
/// WHY: `is_arriving_for` makes the preview loop republish a box on every tick while a viewer is
/// arriving (`src/ui/preview_window/event_loop.rs::place_pinned_siblings`), so reveal uses the
/// pin's current band.
fn publish_the_arriving_owners(owners: Vec<isize>) {
    let arriving = !owners.is_empty();

    let changed = match ARRIVING_OWNERS.lock() {
        Ok(mut list) => {
            let changed = *list != owners;
            *list = owners;
            changed
        }
        Err(_) => false,
    };

    ANY_VIEWER_ARRIVING.store(arriving, Ordering::Release);

    // WHAT changed: the arriving set describes what stands in the band (new ask's frame; arrival
    // or failed arrival removes the wait state). Same repaint debt rule as the live list above.
    if changed {
        the_band_owes_a_repaint();
    }
}

/// Whether this pin's viewer is still `Life::Arriving` (`owner != 0`, `ANY_VIEWER_ARRIVING` fast
/// path, then `ARRIVING_OWNERS` membership). The preview loop asks it before republishing a box:
/// `src/ui/preview_window/event_loop.rs` -> `place_pinned_siblings`.
pub(crate) fn is_arriving_for(owner: isize) -> bool {
    if owner == 0 || !ANY_VIEWER_ARRIVING.load(Ordering::Acquire) {
        return false;
    }

    ARRIVING_OWNERS
        .lock()
        .map(|owners| owners.contains(&owner))
        .unwrap_or(false)
}

/// Outstanding asks as `(resolved_path, owner)` pairs; at most one per owner (`open` drops the
/// owner's old ask before inserting). A pair present means a viewer is owed or standing; the
/// viewer thread itself lives for the run (`ENGINE`), not per ask.
/// Cleared/removed by `close`, `close_the_pin`, `close_all`, `release`, failed create/send.
static ASKED: Lazy<Mutex<Vec<(PathBuf, isize)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Return true and push `(path, owner)` when absent; return false when already asked (no push).
/// CONTRACT: mutates `asks`; `open` relies on the push to make the pair owed and dedup repeat asks.
fn the_ask_is_the_first(asks: &mut Vec<(PathBuf, isize)>, path: &Path, owner: isize) -> bool {
    if asks
        .iter()
        .any(|(asked, asked_owner)| asked == path && *asked_owner == owner)
    {
        return false;
    }

    asks.push((path.to_path_buf(), owner));
    true
}

/// Remove the exact `(path, owner)` ask and return asks left. A same-file pin in another owner
/// is untouched (`owner` is part of the key).
fn let_go_of_the_ask(asks: &mut Vec<(PathBuf, isize)>, path: &Path, owner: isize) -> usize {
    asks.retain(|(asked, asked_owner)| !(asked == path && *asked_owner == owner));
    asks.len()
}

/// Ask for a viewer on `path` in pin `owner`, at creation box `area`, with the pin's `full`
/// mode; return whether a viewer is owed/queued.
/// CONTRACT: false without recording an ask when shutting down, `path` empty, `owner == 0`, or
/// `viewer_pdf_for(path)` is None (poisoned `ENGINE` lock also returns false, after recording);
/// true when the ask already exists (no send) or `Command::Open` was sent. On a new ask, drops
/// any previous ask of this owner (one pin = one document) and
/// spawns the viewer thread lazily; a send failure drops the dead `Engine` and the ask.
/// Ask/seat/command are keyed on the resolved file (`viewer_pdf_for`), not the source name.
pub(crate) fn open(path: &Path, owner: isize, area: Area, full: bool) -> bool {
    if shutting_down() {
        return false;
    }

    if path.as_os_str().is_empty() || owner == 0 {
        return false;
    }

    // Resolved file is the key: whole-converted documents are asked for by source name but
    // opened/navigated as their cached PDF (`viewer_pdf_for`), so ask, Seat and walk compare
    // resolved paths.
    // No resolved file: a cold Full Mode pin whose whole conversion is still owed asks with the
    // source name; opening that would hand Chromium the presentation itself. Return false with no
    // ask; the placement tick retries once the artifact lands (`a_placement_is_owed` ->
    // `whole_pdf_is_owed`).
    let Some(resolved) = viewer_pdf_for(path) else {
        return false;
    };
    let path = resolved.as_path();

    // Key is `(resolved path, owner)`: repeat placement asks for the same pair are no-ops, while
    // another pin's ask for the same file is distinct (`the_ask_is_the_first`).
    match ASKED.lock() {
        Ok(mut asked) => {
            // One pin holds one document: drop this owner's ask for the previous file before
            // recording the new one, so the ask list cannot keep an old viewer owed.
            asked.retain(|(asked_path, asked_owner)| *asked_owner != owner || asked_path == path);

            if !the_ask_is_the_first(&mut asked, path, owner) {
                return true;
            }
        }
        Err(_) => return false,
    }

    let mut engine = match ENGINE.lock() {
        Ok(engine) => engine,
        Err(_) => return false,
    };

    if engine.is_none() {
        // Re-checked under the ENGINE lock: shutdown sets SHUTTING_DOWN before taking ENGINE, so
        // an open that waited on the lock refuses and spawns no thread behind it.
        if shutting_down() {
            if let Ok(mut asked) = ASKED.lock() {
                let_go_of_the_ask(&mut asked, path, owner);
            }
            return false;
        }

        let (sender, receiver) = mpsc::channel();
        let thread = std::thread::spawn(move || viewer_thread(receiver));

        *engine = Some(Engine { sender, thread });
    }

    let taken = engine.as_ref().is_some_and(|engine| {
        engine
            .sender
            .send(Command::Open {
                path: path.to_path_buf(),
                owner,
                area,
                full,
            })
            .is_ok()
    });

    if !taken {
        // Send failed (viewer thread gone): drop the dead Engine so the next open starts a fresh
        // thread, and remove the ask.
        engine.take();

        if let Ok(mut asked) = ASKED.lock() {
            let_go_of_the_ask(&mut asked, path, owner);
        }
    }

    taken
}

/// Publish `area` (screen-pixel `Area`, pin content band inset by `PIN_DOCUMENT_MARGIN_PIXELS`;
/// `src/ui/preview_window/pin_lifecycle.rs::the_documents_area`) for `owner`'s viewer.
/// CONTRACT: no-op when `a_viewer_is_owed(owner)` is false. A box is published for arriving and
/// up viewers alike; only an up viewer (`is_up_for`) is waited on (`wait_for_the_take`), because
/// a viewer not yet on screen has no window to pair with.
///
/// Shortcut: when up, no box in flight for this owner (`a_box_is_not_in_flight`) and
/// `a_viewer_stands_at(owner, area)`, return: a repeated box (pin commit then band) costs no
/// second thread hop/`SetWindowPos`. Never skip an arriving viewer: its reveal needs a box
/// recorded since creation, and a pending in-flight box may differ from `area`.
///
/// ORDER: `taken_before = boxes_taken()` BEFORE `publish_a_box` (the take awaited is after this
/// publish). Then `publish_a_box` and `ask_for_a_pass()` (always called; false when no engine or
/// the send failed); wait up to `VIEWER_CATCH_UP` only when that returned true AND `pairing`
/// (`is_up_for(owner)`).
pub(crate) fn place(owner: isize, area: Area) {
    if !a_viewer_is_owed(owner) {
        return;
    }

    let pairing = is_up_for(owner);
    let asked_at = Instant::now();

    note(&format!(
        "place owner={owner} up={} area={}x{}+{}+{}",
        pairing as u8, area.width, area.height, area.x, area.y
    ));

    // Shortcut: viewer up, no pending box for owner, standing box == area -> no-op. A prior
    // commit + band place for one rectangle otherwise costs two hops and two SetWindowPos calls
    // (STANDING_BOXES, wait_for_the_take).
    // Never skip an arriving viewer: it owes a place recorded since creation (`Seat::place`,
    // `PlacementSync::placed`, `Life::navigated`).
    // Never skip when a box is in flight: a hand out and back inside one pass left a different
    // box in the cell; skipping would let that pending box move the viewer away from `area`.
    if pairing && a_box_is_not_in_flight(owner) && a_viewer_stands_at(owner, area) {
        note("place owed nothing: the viewer stands at that box");
        return;
    }

    // Read before publish: any take counted after `taken_before` belongs to this or a later box
    // (`wait_for_the_take`).
    let taken_before = boxes_taken();

    publish_a_box(owner, area);

    // `ask_for_a_pass` false (no engine / send failed) means no pass will take the box; waiting
    // would burn `VIEWER_CATCH_UP` every drag step for a move never coming.
    if ask_for_a_pass() && pairing {
        let caught_up = wait_for_the_take(taken_before);

        note(&format!(
            "place waited {:.2}ms caught_up={}",
            asked_at.elapsed().as_secs_f64() * 1000.0,
            caught_up as u8
        ));
    }
}

/// Whether this pin's viewer is up, stands somewhere other than `area`, and has no box already
/// in flight: the move/placement repair asked each preview-loop tick through
/// `a_placement_is_owed` (`src/ui/preview_window/pin_lifecycle.rs::the_pins_document_is_not_where_it_belongs`).
/// CONTRACT: `is_up_for(owner) && a_box_is_not_in_flight(owner) && !a_viewer_stands_at(owner, area)`.
/// Reads only published lists/atomics (`LIVE_OWNERS`, `PLACED_BOXES`, `STANDING_BOXES`); no window
/// calls. A lost/hop-delayed placement is repaired by the tick rather than waiting for the next
/// hand-driven box change.
/// WHY in-flight suppression: the take-up carrying the pending box is the answer; re-asking every
/// tick while the viewer thread is slow would flood cells and wake it needlessly.
pub(crate) fn a_move_is_owed(owner: isize, area: Area) -> bool {
    is_up_for(owner) && a_box_is_not_in_flight(owner) && !a_viewer_stands_at(owner, area)
}

/// Whether `STANDING_BOXES` contains an exact `(owner, area)` entry (published from `Life::Shown`
/// hosts each pass). Poisoned lock -> false.
fn a_viewer_stands_at(owner: isize, area: Area) -> bool {
    STANDING_BOXES
        .lock()
        .map(|boxes| {
            boxes
                .iter()
                .any(|(asked, standing)| *asked == owner && *standing == area)
        })
        .unwrap_or(false)
}

/// Whether `PLACED_BOXES` has no pending cell for `owner`. A pending box means the viewer is on
/// its way to a box, so the standing record cannot answer the shortcut in `place`. Poisoned
/// lock -> true.
fn a_box_is_not_in_flight(owner: isize) -> bool {
    PLACED_BOXES
        .lock()
        .map(|boxes| !boxes.iter().any(|(asked, _)| *asked == owner))
        .unwrap_or(true)
}

/// Replace `STANDING_BOXES` with `boxes` (from `the_boxes_the_viewers_stand_at`, called once per
/// `viewer_thread` pass after `Host::settle`). Poisoned lock -> no-op.
/// INVARIANT: only `Life::Shown` hosts are published (`the_boxes_the_viewers_stand_at`); a
/// suspended/arriving viewer stands nowhere here, so a pin returning to screen is placed again
/// (`a_placement_is_owed`). Written per pass so a pre-arrival placement is not recorded as
/// standing before reveal (`Life::navigated`).
fn publish_the_standing_boxes(boxes: Vec<(isize, Area)>) {
    if let Ok(mut standing) = STANDING_BOXES.lock() {
        *standing = boxes;
    }
}

/// `(owner, placement.area())` for each host whose `Life == Shown`; fed to
/// `publish_the_standing_boxes` every pass.
fn the_boxes_the_viewers_stand_at(hosts: &[Host]) -> Vec<(isize, Area)> {
    hosts
        .iter()
        .filter(|host| host.seat.life == Life::Shown)
        .map(|host| (host.seat.owner, host.seat.placement.area()))
        .collect()
}

/// Publish/replace `owner`'s cell in `PLACED_BOXES` with `area` (first-seen owner order kept);
/// other pins' cells untouched. Poisoned lock -> no-op.
fn publish_a_box(owner: isize, area: Area) {
    if let Ok(mut boxes) = PLACED_BOXES.lock() {
        match boxes.iter_mut().find(|(asked, _)| *asked == owner) {
            Some(box_) => box_.1 = area,
            None => boxes.push((owner, area)),
        }
    }
}

/// Request one viewer-thread pass for pending boxes: return true if a wake is already owed/sent
/// (`PLACE_ASKED` swap false -> true) or `Command::Place` was sent.
/// CONTRACT: on no engine, poisoned lock or send failure, clears `PLACE_ASKED` and returns false
/// so later asks still send (a flag left true would freeze all future placement wakes).
fn ask_for_a_pass() -> bool {
    if PLACE_ASKED.swap(true, Ordering::AcqRel) {
        return true;
    }

    let Ok(engine) = ENGINE.lock() else {
        PLACE_ASKED.store(false, Ordering::Release);
        return false;
    };

    match engine.as_ref() {
        Some(engine) if engine.sender.send(Command::Place).is_ok() => true,
        _ => {
            PLACE_ASKED.store(false, Ordering::Release);
            false
        }
    }
}

/// Drain `PLACED_BOXES` whole and return its boxes. ORDER: clear `PLACE_ASKED` BEFORE draining so
/// a box published concurrently after the clear triggers a fresh `Place` wake rather than being
/// stranded without one. Poisoned lock -> empty.
fn take_the_boxes() -> Vec<(isize, Area)> {
    PLACE_ASKED.store(false, Ordering::Release);

    PLACED_BOXES
        .lock()
        .map(|mut boxes| boxes.drain(..).collect())
        .unwrap_or_default()
}

/// Current `TAKES` count (`0` on poisoned lock).
fn boxes_taken() -> u64 {
    TAKES.0.lock().map(|taken| *taken).unwrap_or(0)
}

/// Increment `TAKES` and wake all `wait_for_the_take` waiters; poisoned lock -> no-op.
fn a_box_was_taken() {
    if let Ok(mut taken) = TAKES.0.lock() {
        *taken += 1;
        TAKES.1.notify_all();
    }
}

/// Wait for `TAKES` to exceed `taken_before` within `VIEWER_CATCH_UP`; true on take, false on
/// timeout. Recovers poisoned lock (`into_inner`).
/// WHY: pin HWND move happens on the preview-loop thread, viewer HWND move on the viewer thread
/// one hop later; waiting for the take-up (raised right after `Host::place`'s `SetWindowPos`,
/// before `settle`/pump) lets both land in one frame; never waits for the browser/document.
/// Bounded so a busy browser never blocks the pin thread; a missed take is one frame apart.
fn wait_for_the_take(taken_before: u64) -> bool {
    let mut taken = TAKES.0.lock().unwrap_or_else(|held| held.into_inner());
    let deadline = Instant::now() + VIEWER_CATCH_UP;

    while *taken <= taken_before {
        let left = deadline.saturating_duration_since(Instant::now());

        if left.is_zero() {
            return false;
        }

        let (guard, waited) = TAKES
            .1
            .wait_timeout(taken, left)
            .unwrap_or_else(|held| held.into_inner());
        taken = guard;

        // GOTCHA: wait_timeout may report timeout with a take landing at the deadline; only
        // `timed_out() && *taken <= taken_before` is a miss (re-check count before deciding).
        if waited.timed_out() && *taken <= taken_before {
            return false;
        }
    }

    true
}

/// Whether `owner != 0` has an entry in `ASKED` (viewer owed or standing; ask outlives arrival).
/// Called by `place` and `a_placement_is_owed`; reads no window state. Poisoned lock -> false.
fn a_viewer_is_owed(owner: isize) -> bool {
    owner != 0
        && ASKED
            .lock()
            .map(|asked| asked.iter().any(|(_, asked_owner)| *asked_owner == owner))
            .unwrap_or(false)
}

/// Let go of this pin's viewer for `path`: close its controller/HWND (environment stays warm per
/// `webview_pdf_idle`, `viewer_thread`) by sending one `Command::Close` per ask matched.
/// CONTRACT: resolves `path` with `viewer_pdf_for` first (asks are keyed on the resolved file, as
/// `open` keys them), so a close by source name
/// (`src/ui/preview_window/pin_swap.rs::take_down_pinned_media`) removes the ask opened on its
/// cached PDF; if the resolved pair is absent (artifact gone), drops and closes all asks of
/// `owner` (one pin holds one document). Poisoned lock -> return; no engine -> asks already
/// removed, no command sent.
pub(crate) fn close(path: &Path, owner: isize) {
    let resolved = viewer_pdf_for(path).unwrap_or_else(|| path.to_path_buf());

    let files = match ASKED.lock() {
        Ok(mut asked) => {
            let before = asked.len();
            let left = let_go_of_the_ask(&mut asked, &resolved, owner);
            if left < before {
                vec![resolved]
            } else {
                let files: Vec<PathBuf> = asked
                    .iter()
                    .filter(|(_, asked_owner)| *asked_owner == owner)
                    .map(|(asked_path, _)| asked_path.clone())
                    .collect();
                asked.retain(|(_, asked_owner)| *asked_owner != owner);
                files
            }
        }
        Err(_) => return,
    };

    let engine = match ENGINE.lock() {
        Ok(engine) => engine,
        Err(_) => return,
    };

    let Some(held) = engine.as_ref() else {
        return;
    };

    for file in files {
        let _ = held.sender.send(Command::Close { path: file, owner });
    }
}

/// Clear `ASKED` and send `Command::CloseAll`: close every host, keep the environment warm under
/// `webview_pdf_idle` (viewer thread starts the warm clock when hosts empty). Poisoned lock /
/// no engine -> no command sent. Callers: `end_pin_state` (pin end) and
/// `take_down_pinned_media` when no valid owner HWND exists.
pub(crate) fn close_all() {
    if let Ok(mut asked) = ASKED.lock() {
        asked.clear();
    }

    let engine = match ENGINE.lock() {
        Ok(engine) => engine,
        Err(_) => return,
    };

    if let Some(engine) = engine.as_ref() {
        let _ = engine.sender.send(Command::CloseAll);
    }
}

/// Clear `ASKED` and send `Command::Release`: close every viewer, drop the WebView2 environment,
/// end this thread's recorded browser PIDs and clear placement cells, WITHOUT setting
/// `SHUTTING_DOWN` or ending the thread; the next pin creates a fresh environment.
/// WHY: resume-from-sleep path (`src/ui/preview_window/event_loop.rs::run_preview_window`);
/// `webview_preview::release()` has already ended every browser child of this process via
/// `engine_processes::end_our_browsers`, and the environment cannot survive that (controllers
/// would fail until TTL, forever under `Indefinite`). Clearing asks makes a standing pin re-ask.
/// CONTRACT: send failure drops the dead `Engine` (`ENGINE = None`) so the next `open` spawns a
/// fresh thread; no engine -> no-op.
pub(crate) fn release() {
    if let Ok(mut asked) = ASKED.lock() {
        asked.clear();
    }

    let sender = match ENGINE.lock() {
        Ok(engine) => engine.as_ref().map(|engine| engine.sender.clone()),
        Err(_) => return,
    };

    if let Some(sender) = sender {
        if sender.send(Command::Release).is_err() {
            // Viewer thread gone (e.g. panic in a browser callback): drop the dead Engine so the
            // next open spawns a new thread.
            if let Ok(mut engine) = ENGINE.lock() {
                *engine = None;
            }
        }
    }
}

/// Send `Command::Wake` so `viewer_thread` re-evaluates its kept-environment deadline
/// (`warm_time_left` for `webview_pdf_idle`/away timer; the wait is a deadline, not a poll).
/// Called on every config reload (`src/ui/preview_window/event_loop.rs::apply_config_reload_diff`).
/// No engine / poisoned lock -> no-op.
pub(crate) fn wake() {
    let Ok(engine) = ENGINE.lock() else {
        return;
    };

    if let Some(engine) = engine.as_ref() {
        let _ = engine.sender.send(Command::Wake);
    }
}

/// Shut down the viewer: set `SHUTTING_DOWN` (SeqCst), take `ENGINE`, send `Command::Shutdown`
/// and join the viewer thread (closes hosts/env and this thread's recorded browser PIDs); then
/// `end_our_browsers` for any of this process's browsers left and `remove_profile_for_pid` for
/// this run's profile folders.
/// ORDER: latch is set before taking `ENGINE` so a racing `open` sees it (it also re-checks under
/// the `ENGINE` lock). CONTRACT: safe with no engine; called at app exit (`src/main.rs`).
/// XREF: mirrors `src/engines/webview_preview/pages.rs::shutdown`.
pub(crate) fn shutdown() {
    SHUTTING_DOWN.store(true, Ordering::SeqCst);
    let engine = ENGINE.lock().ok().and_then(|mut engine| engine.take());

    if let Some(engine) = engine {
        let _ = engine.sender.send(Command::Shutdown);
        let _ = engine.thread.join();
    }

    // GOTCHA: WebView2 browser processes belong to the runtime, so reap any of this process's
    // browser children left behind (`engine_processes::end_our_browsers`, same as hover shutdown)
    // and remove this run's profile folders (`webview_preview::remove_profile_for_pid`).
    crate::app::engine_processes::end_our_browsers();
    crate::engines::webview_preview::remove_profile_for_pid(std::process::id());
}

/// One viewer's non-window state: resolved file, owner pin, pin's `full` mode (walk eligibility),
/// reveal state `life`, placement tracker, and the `NavigationCompleted` arrival flag.
struct Seat {
    /// Resolved file Chromium was given (`viewer_pdf_for` output), not the source name.
    path: PathBuf,
    owner: isize,
    /// Pin's own document mode at ask time (`Command::Open`): `a_walk_keeps_it` requires `full`
    /// on both sides; `pdf_full_mode` is only the starting value.
    full: bool,
    life: Life,
    /// Latest recorded box + `placed` flag; `Life::navigated` requires `placed()` since creation
    /// or navigation.
    placement: PlacementSync,
    /// Latched `NavigationCompleted::IsSuccess` answer; reset by `Host::navigates_to`.
    arrived: bool,
}

impl Seat {
    fn create(path: &Path, owner: isize, area: Area, full: bool) -> Self {
        Self {
            path: path.to_path_buf(),
            owner,
            full,
            life: Life::Arriving,
            placement: PlacementSync::new(area),
            arrived: false,
        }
    }

    fn place(&mut self, area: Area) {
        self.placement.record(area);
    }

    fn a_walk_keeps_it(&self, path: &Path, owner: isize, full: bool) -> bool {
        self.owner == owner
            && self.path != path
            && self.life == Life::Shown
            && a_walk_between_documents_keeps_the_viewer(&self.path, path, self.full, full)
    }

    fn replaced_by(&self, path: &Path, owner: isize) -> bool {
        self.owner == owner && self.path != path
    }
}

/// One viewer host: `Seat` plus the shared `WebView2Host` surface, navigation handler/channel,
/// deadline and suspend flag.
struct Host {
    seat: Seat,
    surface: WebView2Host,
    /// Deadline (`NAVIGATION_TIMEOUT`) for the current navigation wait (`settle`); reset by
    /// `navigates_to`.
    deadline: Instant,
    answer: Receiver<bool>,
    /// Registered handler + token. CONTRACT: handler must stay alive and be removed with its
    /// token (`webview_host::register_navigation_completed`); dropping it alone does not
    /// unsubscribe. `Host::navigates_to` removes the previous token.
    navigation: Option<(
        ICoreWebView2NavigationCompletedEventHandler,
        EventRegistrationToken,
    )>,
    /// True only after the browser confirmed `TrySuspend` (`Some(true)`); refusal/unanswered
    /// leaves false so `settle` retries while off screen.
    suspended: bool,
}

impl Host {
    /// Create the hidden popup owned by `owner` pin + controller + navigation handler + initial
    /// `Navigate`; `None` cleans partial state. `NAVIGATION_TIMEOUT` bounds controller creation
    /// and the `settle` navigation wait.
    fn create(
        environment: &ICoreWebView2Environment,
        path: &Path,
        owner: isize,
        area: Area,
        full: bool,
    ) -> Option<Self> {
        register_class();

        let owner_window = HWND(owner as *mut _);
        let deadline = Instant::now() + NAVIGATION_TIMEOUT;

        let hwnd = webview_host::create_host_window(
            WINDOW_EX_STYLE(0),
            VIEWER_CLASS,
            w!("Rust Hover Preview"),
            area,
            Some(owner_window),
        )?;

        let Some(controller) = create_controller(environment.clone(), hwnd, deadline) else {
            trace("pdf: no controller");
            unsafe {
                let _ = DestroyWindow(hwnd);
            }
            return None;
        };

        let webview = unsafe { controller.CoreWebView2().ok() };
        let Some(webview) = webview else {
            unsafe {
                let _ = controller.Close();
                let _ = DestroyWindow(hwnd);
            }
            return None;
        };

        configure(&webview);
        let mut surface = WebView2Host::new(hwnd, controller, webview);

        let Some(url) = file_url(path) else {
            surface.close();
            return None;
        };

        let (sender, answer) = mpsc::channel::<bool>();
        let Some(navigation) = register_navigation_completed(surface.webview(), move |arrived| {
            let _ = sender.send(arrived);
        }) else {
            trace("pdf: no navigation handler");
            surface.close();
            return None;
        };

        let wide_url = wide(&url);
        if unsafe { surface.webview().Navigate(PCWSTR(wide_url.as_ptr())) }.is_err() {
            trace("pdf: would not navigate");
            surface.close();
            return None;
        }

        trace(&format!("pdf: navigating to {}", path.display()));

        Some(Self {
            seat: Seat::create(path, owner, area, full),
            surface,
            deadline,
            answer,
            navigation: Some(navigation),
            suspended: false,
        })
    }

    /// Advance this host one pass: while `Arriving`, read the `NavigationCompleted` answer (no
    /// answer and past `deadline` -> close; disconnected -> close) and apply `Life::navigated`
    /// (reveal only when arrived && a box recorded since creation -> `reveal`; failure -> close).
    /// Then, if `life.is_up()`, reconcile `Shown`/`Suspended` with `the_document_is_on_the_screen()`:
    /// `Suspended` and off screen with `suspended == false` retries `suspend`; `Step::Suspend`/
    /// `Resume` call `suspend`/`wake`.
    fn settle(&mut self) {
        if self.seat.life.is_arriving() {
            if !self.seat.arrived {
                match self.answer.try_recv() {
                    Ok(arrived) => self.seat.arrived = arrived,
                    Err(mpsc::TryRecvError::Empty) if Instant::now() >= self.deadline => {
                        trace(&format!(
                            "pdf: gave up on {} after {} s",
                            self.seat.path.display(),
                            NAVIGATION_TIMEOUT.as_secs()
                        ));
                        self.close();
                        return;
                    }
                    Err(mpsc::TryRecvError::Empty) => return,
                    Err(mpsc::TryRecvError::Disconnected) => {
                        self.close();
                        return;
                    }
                }
            }

            match self
                .seat
                .life
                .navigated(self.seat.arrived, self.seat.placement.placed())
            {
                Step::Reveal => self.reveal(),
                Step::Close => {
                    trace(&format!(
                        "pdf: nothing arrived for {}",
                        self.seat.path.display()
                    ));
                    self.close();
                    return;
                }
                _ => {}
            }
        }

        if !self.seat.life.is_up() {
            return;
        }

        let running = self.the_document_is_on_the_screen();

        // Retry path: `life` is already `Suspended` but `suspended == false` means `TrySuspend`
        // was refused/unanswered; ask again on this pass while the pin stays off screen.
        if !running && self.seat.life == Life::Suspended && !self.suspended {
            self.suspend();
            return;
        }

        match self.seat.life.settle(running) {
            Step::Suspend => self.suspend(),
            Step::Resume => self.wake(),
            _ => {}
        }
    }

    /// Navigate the standing WebView to `path` (walk kept by `Seat::a_walk_keeps_it`). Removes the
    /// previous handler token, registers a new `NavigationCompleted` channel, calls `Navigate`,
    /// and on success resets deadline/path/`arrived`/`placement.placed()`/`life = Arriving` so
    /// reveal waits for a fresh box.
    /// CONTRACT: false on bad URL/handler/Navigate failure leaves `seat.life`/`answer` unchanged;
    /// caller (`viewer_thread`) then closes this host via `Seat::replaced_by` and creates a new
    /// one. GOTCHA: old handler token is removed before re-registering; on a later failure the
    /// just-registered handler is dropped without `remove_NavigationCompleted` (host closes).
    fn navigates_to(&mut self, path: &Path) -> bool {
        let Some(url) = file_url(path) else {
            return false;
        };

        let (sender, answer) = mpsc::channel::<bool>();
        let wide_url = wide(&url);

        if let Some((previous, previous_token)) = self.navigation.take() {
            unsafe {
                let _ = self
                    .surface
                    .webview()
                    .remove_NavigationCompleted(previous_token);
            }
            drop(previous);
        }

        let Some(navigation) =
            register_navigation_completed(self.surface.webview(), move |arrived| {
                let _ = sender.send(arrived);
            })
        else {
            return false;
        };

        if unsafe { self.surface.webview().Navigate(PCWSTR(wide_url.as_ptr())) }.is_err() {
            return false;
        }

        self.navigation = Some(navigation);
        self.answer = answer;
        self.deadline = Instant::now() + NAVIGATION_TIMEOUT;
        self.seat.path = path.to_path_buf();
        self.seat.arrived = false;
        self.seat.placement.reset_placed();
        self.seat.life = Life::Arriving;

        let area = self.seat.placement.area();
        note(&format!(
            "navigate owner={} to {} at {}x{}+{}+{}",
            self.seat.owner,
            path.display(),
            area.width,
            area.height,
            area.x,
            area.y
        ));
        trace(&format!("pdf: stepping to {}", path.display()));

        true
    }

    fn the_document_is_on_the_screen(&self) -> bool {
        unsafe {
            IsWindowVisible(self.surface.hwnd()).as_bool()
                && IsWindowVisible(self.owner()).as_bool()
                && !IsIconic(self.owner()).as_bool()
        }
    }

    fn owner(&self) -> HWND {
        HWND(self.seat.owner as *mut _)
    }

    fn put_the_window(&self) {
        self.surface.move_window(
            self.seat.placement.area(),
            HWND::default(),
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }

    /// Called from `settle` on `Arriving -> Shown`: restore memory target, move/bounds/show HWND +
    /// controller, raise band repaint debt, take caret.
    fn reveal(&mut self) {
        if !self.surface.restore_memory_target() {
            trace("pdf: the browser memory target was not restored");
        }
        self.put_the_window();
        self.surface.set_visible(true);
        self.surface.show_window(true);
        self.surface.set_bounds_to_client();

        the_band_owes_a_repaint();
        self.take_the_caret();

        let area = self.seat.placement.area();
        trace(&format!(
            "pdf: shown {} at {}x{}+{}+{}",
            self.seat.path.display(),
            area.width,
            area.height,
            area.x,
            area.y
        ));
    }

    fn take_the_caret(&self) {
        if !pdf_autofocus() {
            return;
        }

        // GOTCHA: `MoveFocus` on an inactive host takes nothing, and the ordinary band cannot be
        // raised over the listing by a background process (`HWND_TOP` refused to a non-foreground
        // process). Flip the owner over the listing first, as the pin's own raise does:
        // `HWND_TOPMOST` then `HWND_NOTOPMOST` (no move/size/activate) leaves it at the front of
        // the ordinary band; then ask foreground (`SetForegroundWindow`) in case Windows grants it.
        // WHY needed most on late reveals: a whole-converted deck arrives long after the pin's
        // press, while a cached whole document reveals under the press with the pin already front.
        let owner = self.owner();
        let foreground = unsafe { GetForegroundWindow() };
        if !owner.0.is_null()
            && a_reveal_must_raise_its_owner(true, pin_always_on_top(), foreground == owner)
            && self.the_document_is_on_the_screen()
        {
            unsafe {
                let _ = SetWindowPos(
                    owner,
                    HWND_TOPMOST,
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                );
                let _ = SetWindowPos(
                    owner,
                    HWND_NOTOPMOST,
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                );
            }
            note("pdf: reveal raised its pin over the listing");
        }
        if !owner.0.is_null() && foreground != owner {
            unsafe {
                let _ = SetForegroundWindow(owner);
            }
        }

        unsafe {
            let _ = self
                .surface
                .controller()
                .MoveFocus(COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC);
        }
    }

    /// Record `area` on the seat first (`Seat::place` sets `PlacementSync::placed`, required by
    /// `Life::navigated`). Only `life.is_up()` hosts (`Shown`/`Suspended`, not `Arriving`) move
    /// the HWND and re-bound the controller; a not-up host keeps the box for its reveal.
    fn place(&mut self, area: Area) {
        self.seat.place(area);

        if !self.seat.life.is_up() {
            note(&format!(
                "take owner={} not up: the box is kept for the reveal",
                self.seat.owner
            ));
            return;
        }

        let moving = Instant::now();
        self.put_the_window();
        let moved = moving.elapsed();
        let bounds = Instant::now();
        self.surface.set_bounds_to_client();

        note(&format!(
            "take owner={} area={}x{}+{}+{} move={:.2}ms bounds={:.2}ms",
            self.seat.owner,
            area.width,
            area.height,
            area.x,
            area.y,
            moved.as_secs_f64() * 1000.0,
            bounds.elapsed().as_secs_f64() * 1000.0
        ));
    }

    /// Hide controller + HWND, raise band repaint debt, `TrySuspend` (wait up to `SUSPEND_TIMEOUT`).
    /// Only `Some(true)` lowers the memory target and sets `suspended`; refusal/timeout/error/no
    /// `ICoreWebView2_3` leave it false so `settle` retries while off screen.
    fn suspend(&mut self) {
        if self.suspended {
            return;
        }

        self.surface.set_visible(false);
        self.surface.show_window(false);
        the_band_owes_a_repaint();

        let Ok(webview) = self.surface.webview().cast::<ICoreWebView2_3>() else {
            trace("pdf: this runtime does not suspend; the controller is hidden and no more");
            return;
        };

        let (sender, receiver) = mpsc::channel::<bool>();
        unsafe {
            let handler = TrySuspendCompletedHandler::create(Box::new(move |_code, successful| {
                let _ = sender.send(successful);
                Ok(())
            }));
            if webview.TrySuspend(&handler).is_err() {
                trace("pdf: the browser would not be asked to suspend");
                return;
            }
        }

        // `suspended` latches only on `Some(true)`: refusal/timeout leaves it false so `settle`
        // retries `suspend` on a later pass while the pin stays off screen.
        match wait_for_suspend(&receiver) {
            Some(true) => {
                // Lower the hidden browser's memory target too: a suspended viewer otherwise keeps
                // its working set at the normal level while its pin is off screen.
                if !self.surface.lower_memory_target() {
                    trace("pdf: the browser memory target was not lowered");
                }
                self.suspended = true;
                note(&format!(
                    "suspend owner={} (the pin is not on the screen)",
                    self.seat.owner
                ));
                trace(&format!("pdf: suspended {}", self.seat.path.display()));
            }
            Some(false) => trace("pdf: the browser refused to suspend"),
            None => trace("pdf: the browser did not answer the suspend in time"),
        }
    }

    /// Resume a suspended viewer: restore memory target first, then `Resume`, show controller +
    /// window, take caret, raise repaint debt. No move/bounds here: `Host::place` already moved
    /// the hidden window (`Life::is_up()` includes `Suspended`).
    fn wake(&mut self) {
        // Restore the memory target before the window is shown again (lowered in `suspend`).
        if !self.surface.restore_memory_target() {
            trace("pdf: the browser memory target was not restored");
        }

        if !self.suspended {
            return;
        }

        self.suspended = false;
        self.surface.resume();
        self.surface.set_visible(true);
        self.surface.show_window(true);

        self.take_the_caret();
        the_band_owes_a_repaint();
        let area = self.seat.placement.area();
        note(&format!(
            "resume owner={} at {}x{}+{}+{}",
            self.seat.owner, area.width, area.height, area.x, area.y
        ));

        trace(&format!("pdf: resumed {}", self.seat.path.display()));
    }

    /// Idempotent via `Life::closed`; first call closes controller then destroys HWND.
    fn close(&mut self) {
        if self.seat.life.closed() == Step::Nothing {
            return;
        }

        self.surface.close();
        trace(&format!("pdf: closed {}", self.seat.path.display()));
    }
}

/// Wait for the browser's suspend answer while pumping this thread's messages.
///
/// CONTRACT: bounded by `SUSPEND_TIMEOUT`; returns `None` on timeout or when the queue is gone
/// (`pump_until` `Err(TimedOut | Gone)`). `SUSPEND_TIMER` (2) is the `pump_until` timer id.
fn wait_for_suspend(receiver: &Receiver<bool>) -> Option<bool> {
    const SUSPEND_TIMER: usize = 2;

    pump_until(SUSPEND_TIMEOUT, SUSPEND_TIMER, || receiver.try_recv().ok()).ok()
}

/// Strip Chromium's document furniture: dev tools, status bar and page web messages off.
///
/// CONTRACT: only `SetAreDevToolsEnabled(false)`, `SetIsStatusBarEnabled(false)` and
/// `SetIsWebMessageEnabled(false)` are called; context menu, `Ctrl+F`/`Ctrl+wheel`/`Ctrl+C`
/// accelerators and zoom remain Chromium defaults (module docs: the document is used as a document).
fn configure(webview: &ICoreWebView2) {
    unsafe {
        if let Ok(settings) = webview.Settings() {
            let _ = settings.SetAreDevToolsEnabled(false);
            let _ = settings.SetIsStatusBarEnabled(false);
            let _ = settings.SetIsWebMessageEnabled(false);
        }
    }
}

/// Whether a caret-asking reveal must first raise its owner: autofocus on, ordinary band (not
/// always-on-top) and the pin not already foreground.
///
/// Caller `Host::take_the_caret` checks `pdf_autofocus()` first and passes `true`; the raise is
/// `HWND_TOPMOST` then `HWND_NOTOPMOST` on the owner before `SetForegroundWindow`/`MoveFocus`.
fn a_reveal_must_raise_its_owner(
    autofocus: bool,
    always_on_top: bool,
    owner_is_the_foreground: bool,
) -> bool {
    autofocus && !always_on_top && !owner_is_the_foreground
}

/// Whether a pin stands in the topmost band: delegates to
/// `crate::ui::preview_window::pin_always_on_top` (config `pin_always_on_top`, tray
/// `Always on Top → Enable`, default `DEFAULT_PIN_ALWAYS_ON_TOP`; detached pins may use their own
/// value unless `pin_always_on_top_affect_detached_window` is on).
fn pin_always_on_top() -> bool {
    crate::ui::preview_window::pin_always_on_top()
}

/// Whether a pinned viewer takes the caret on reveal and resume (`Preview Settings → Document →
/// Pin Mode → Get Focused`; default `true`, `DEFAULT_PDF_AUTOFOCUS`).
///
/// CONTRACT: read live by `Host::take_the_caret` (called from `reveal` and `wake`) and by
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_ask_keyboard_back`; a row moved while a viewer
/// stands applies at the next reveal/resume. Poisoned `CONFIG` -> `true`.
pub(crate) fn pdf_autofocus() -> bool {
    crate::CONFIG
        .lock()
        .map(|config| config.pdf_autofocus)
        .unwrap_or(true)
}

/// Whether a walk from `showing` to `coming` in one pin keeps the standing browser as a
/// navigation instead of closing it and making a new viewer (`Host::navigates_to`).
///
/// CONTRACT: `chromium_draws` with the pin's own `full` mode on both sides — both files must be
/// Chromium-drawable (PDF or resolved whole artifact) and both full mode. Caller
/// `Seat::a_walk_keeps_it` additionally requires same owner, a different path and `Life::Shown`;
/// any other step closes the viewer and creates one for the coming file (`Seat::replaced_by`).
pub(crate) fn a_walk_between_documents_keeps_the_viewer(
    showing: &Path,
    coming: &Path,
    showing_full: bool,
    coming_full: bool,
) -> bool {
    chromium_draws(showing, showing_full) && chromium_draws(coming, coming_full)
}

/// The file Chromium is given for `path`, if any: the PDF itself, or a whole-document artifact
/// already in the document cache.
///
/// CONTRACT: cache reads only, no engine or conversion started and nothing waited on; `None`
/// when no whole artifact has landed (callers fall back to the hover page or wait on
/// `whole_pdf_is_owed`).
///
/// Arms, in order: `pdf_preview::is_pdf_file` -> `path`; Office document
/// (`office_formats::page_engine`): `MicrosoftOffice` -> `whole_supported(path)` then
/// `whole_page_for`; `ranges_hover()` engines (LibreOffice, ArtCraft trio) -> `whole_page_for`;
/// non-ranged (`ONLYOFFICE`) -> `engine_page_for` (its single conversion); LibreOffice's own list
/// (`libre_formats::engine_page_kind == Some(PreviewType::Libre)`) -> `whole_page_for(LibreOffice)`;
/// Calibre (`calibre_formats::is_engine_ebook`) -> `calibre_render::rendered_page` only when
/// `src/readers/pdf_preview.rs::page_dimensions` opens it through `Windows.Data.Pdf`.
///
/// GOTCHA: the cache key includes the engine name, so another engine's artifact never opens as
/// this engine's work (Microsoft Office reads only its own `-full` key). GOTCHA: a ranged engine's
/// hover artifact (plain engine key, page 1) is never returned; the pin gets the `-full` artifact
/// (`document_cache::whole_engine`) or `None` until it lands. Microsoft Office whole export covers
/// Word/Excel/PowerPoint (`office_formats::app_for`); Excel uses its print pipeline and is refused
/// on a machine with no printer.
pub(crate) fn viewer_pdf_for(path: &Path) -> Option<PathBuf> {
    if crate::readers::pdf_preview::is_pdf_file(path) {
        return Some(path.to_path_buf());
    }

    if let Some(engine) = office_formats::page_engine(path) {
        return match engine {
            // Microsoft Office: only its own `-full` export may open, only for a family `app_for` knows.
            OfficeEngine::MicrosoftOffice => crate::engines::office_render::whole_supported(path)
                .then(|| office_preview::whole_page_for(path, engine))
                .flatten(),
            // Ranged hover engine (LibreOffice, ArtCraft trio): only the `-full` artifact, never the hover page.
            engine if engine.ranges_hover() => office_preview::whole_page_for(path, engine),
            engine => office_preview::engine_page_for(path, engine),
        };
    }

    if libre_formats::engine_page_kind(path) == Some(PreviewType::Libre) {
        return office_preview::whole_page_for(path, OfficeEngine::LibreOffice);
    }

    if calibre_formats::is_engine_ebook(path) {
        let page = crate::engines::calibre_render::rendered_page(path)?;
        return crate::readers::pdf_preview::page_dimensions(&page)
            .is_some()
            .then_some(page);
    }

    None
}

/// The engine whose whole document a pin of `path` can open, if any.
///
/// CONTRACT: Office document -> its `ranges_hover()` engine (LibreOffice, WordCraft/GridCraft/
/// DeckCraft) or `MicrosoftOffice` when `office_render::whole_supported(path)`; LibreOffice's own
/// list (`libre_formats::engine_page_kind == Some(PreviewType::Libre)`) -> LibreOffice; `None` for
/// ONLYOFFICE (one whole conversion already), Calibre books (whole already) and PDFs.
fn whole_conversion_engine_for(path: &Path) -> Option<OfficeEngine> {
    if let Some(engine) = office_formats::page_engine(path) {
        if engine.ranges_hover() {
            return Some(engine);
        }
        if engine == OfficeEngine::MicrosoftOffice
            && crate::engines::office_render::whole_supported(path)
        {
            return Some(engine);
        }
        return None;
    }

    (libre_formats::engine_page_kind(path) == Some(PreviewType::Libre))
        .then_some(OfficeEngine::LibreOffice)
}

/// Whether the `-full` whole artifact for `path` is present, cheaply for polling
/// (`whole_pdf_is_owed`).
///
/// CONTRACT: LibreOffice/CLI `usable` reads the 5-byte `%PDF-` header; MicrosoftOffice only asks
/// `office_render::held_whole_page` (cache lookup/stat). No `page_dimensions` parse here — the
/// real check is `office_preview::whole_page_for` in `viewer_pdf_for`; unknown engine -> `false`.
fn whole_pdf_is_present(path: &Path, engine: OfficeEngine) -> bool {
    match engine {
        OfficeEngine::MicrosoftOffice => {
            crate::engines::office_render::held_whole_page(path).is_some()
        }
        OfficeEngine::LibreOffice => {
            crate::engines::libreoffice_render::whole_rendered_page(path).is_some()
        }
        engine if engine.is_cli() => {
            crate::engines::cli_office_render::whole_rendered_page(path, engine).is_some()
        }
        _ => false,
    }
}

/// Whether the whole conversion for `path` was refused: the refusal mark under the engine's
/// `-full` key, ending `whole_pdf_is_owed`'s wait so the pin keeps the hover's page.
fn whole_pdf_was_refused(path: &Path, engine: OfficeEngine) -> bool {
    match engine {
        OfficeEngine::MicrosoftOffice => crate::engines::office_render::whole_refused(path),
        OfficeEngine::LibreOffice => crate::engines::libreoffice_render::whole_refused(path),
        engine if engine.is_cli() => crate::engines::cli_office_render::whole_refused(path, engine),
        _ => false,
    }
}

/// Whether a pin of `path` still owes its whole document.
///
/// CONTRACT: `full` is the pin's own mode
/// (`src/ui/preview_window/pin_lifecycle.rs::the_pinned_document_is_full`, or
/// `the_take_ups_document_mode` while a pin is being built), not `pdf_full_mode`: `full` false ->
/// `false`; else `whole_conversion_engine_for` must resolve an engine and its `-full` artifact must
/// be neither present (`whole_pdf_is_present`) nor refused (`whole_pdf_was_refused`). Microsoft
/// Office additionally requires `office_render::enabled()` (`PreviewType::Document` gate).
///
/// This is the wait behind a pin of such a file:
/// `src/ui/preview_window/pin_install.rs::wait_for_the_whole_document` polls it (`WHOLE_PDF_POLL`,
/// inside `pin_media_load`) and starts the conversion via `request_the_whole_pdf`. Landed -> the
/// pin swaps to the whole document; refused -> it keeps the hover's first page and the wait ends.
pub(crate) fn whole_pdf_is_owed(path: &Path, full: bool) -> bool {
    full && whole_conversion_engine_for(path).is_some_and(|engine| {
        if engine == OfficeEngine::MicrosoftOffice && !crate::engines::office_render::enabled() {
            return false;
        }
        !whole_pdf_is_present(path, engine) && !whole_pdf_was_refused(path, engine)
    })
}

/// Ask the engine for the whole document where a pin is owed one (`whole_pdf_is_owed`).
///
/// CONTRACT: routes by `whole_conversion_engine_for`: MicrosoftOffice -> `office_render::request_whole`,
/// LibreOffice -> `libreoffice_render::request_whole`, CLI engine (`OfficeEngine::is_cli`) ->
/// `cli_office_render::request_whole`; each is a no-op when the artifact is already present or
/// refused and converts on the engine's own worker thread. Unknown -> no-op.
pub(crate) fn request_the_whole_pdf(path: &Path) {
    match whole_conversion_engine_for(path) {
        Some(OfficeEngine::MicrosoftOffice) => crate::engines::office_render::request_whole(path),
        Some(OfficeEngine::LibreOffice) => crate::engines::libreoffice_render::request_whole(path),
        Some(engine) if engine.is_cli() => {
            crate::engines::cli_office_render::request_whole(path, engine)
        }
        _ => {}
    }
}

/// Whether a pin hands `path` to Chromium's viewer: the pin's own `full` mode is on and
/// `viewer_pdf_for(path)` resolves a file.
///
/// CONTRACT: `full` is the pin's own mode, not the setting, so a pin switched whole from its menu
/// is Chromium-drawn however `pdf_full_mode` stands. Read by
/// `a_walk_between_documents_keeps_the_viewer` on the viewer thread, whose mode travels with
/// `Command::Open` and lives on the `Seat`.
pub(crate) fn chromium_draws(path: &Path, full: bool) -> bool {
    full && viewer_pdf_for(path).is_some()
}

/// Whether this pin's band is owed a placement or a close: the preview loop's tick question
/// (`src/ui/preview_window/pin_lifecycle.rs::the_pins_document_is_not_where_it_belongs`).
///
/// CONTRACT: `owner == 0` -> `false`. `the_band_is_a_documents == false` -> `true` when this pin
/// has a viewer up, arriving or asked for (caller `place_pinned_siblings` closes it with
/// `close_the_pin`); else `false`. `the_band_is_a_documents == true`: viewer up -> `a_move_is_owed`;
/// no viewer up -> `true` unless one is arriving or already asked for (no second ask).
///
/// Reads the published lists (`ASKED`, `LIVE_OWNERS`, `ARRIVING_OWNERS`, `STANDING_BOXES`,
/// `PLACED_BOXES`) and `ANY_VIEWER_*` atomics; no window calls.
pub(crate) fn a_placement_is_owed(owner: isize, area: Area, the_band_is_a_documents: bool) -> bool {
    if owner == 0 {
        return false;
    }

    if !the_band_is_a_documents {
        return a_viewer_is_owed(owner) || is_up_for(owner) || is_arriving_for(owner);
    }

    if is_up_for(owner) {
        return a_move_is_owed(owner, area);
    }

    !(is_arriving_for(owner) || a_viewer_is_owed(owner))
}

/// Close every viewer this pin holds or is owed; browser environment stays warm (`viewer_thread`).
///
/// CONTRACT: drains this owner's `ASKED` entries and sends one `Command::Close` per file to the
/// viewer thread. No-op for `owner == 0`, poisoned `ASKED`/`ENGINE`, or no engine. Per-path
/// `close` resolves the path first; this fn trusts the asks' resolved keys.
pub(crate) fn close_the_pin(owner: isize) {
    if owner == 0 {
        return;
    }

    let files = match ASKED.lock() {
        Ok(mut asked) => {
            let files: Vec<PathBuf> = asked
                .iter()
                .filter(|(_, asked_owner)| *asked_owner == owner)
                .map(|(path, _)| path.clone())
                .collect();

            asked.retain(|(_, asked_owner)| *asked_owner != owner);

            files
        }
        Err(_) => return,
    };

    let engine = match ENGINE.lock() {
        Ok(engine) => engine,
        Err(_) => return,
    };

    if let Some(held) = engine.as_ref() {
        for path in files {
            let _ = held.sender.send(Command::Close {
                path: path.to_path_buf(),
                owner,
            });
        }
    }
}

fn register_class() {
    static REGISTERED: AtomicBool = AtomicBool::new(false);
    webview_host::register_host_class(&REGISTERED, VIEWER_CLASS, Some(window_proc));
}

/// Whether an environment kept after its last viewer has been warm as long as the TTL setting
/// says; delegates to `crate::app::afk::engine_is_idle`.
///
/// CONTRACT: `Away` = run away (`afk::until_away`) OR `idle_for >= afk::timer_duration()`;
/// `Seconds(n)` at `idle_for >= n` (0 immediate); `Indefinite` never. Config read live each call,
/// so a changed timer applies to an already warm environment.
fn warm_expired_for(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
}

/// `warm_expired_for` of `CONFIG.webview_pdf_idle` in force; poisoned lock -> `EngineIdle::Away`.
fn warm_expired(idle_for: Duration) -> bool {
    let idle = crate::CONFIG
        .lock()
        .map(|config| config.webview_pdf_idle)
        .unwrap_or(EngineIdle::Away);

    warm_expired_for(idle, idle_for)
}

/// Time left until the kept environment is due to be let go, or `None` while its setting keeps it
/// until a command (`Indefinite`).
///
/// CONTRACT: `Seconds(n)` = `since + n`; `Away` = min(`since + timer_duration()`,
/// `now + until_away()` when activity was recorded, else `since + timer_duration()`); returned as
/// `deadline.saturating_duration_since(now)` (never negative, `0` when expired).
fn warm_time_left(idle: EngineIdle, since: Instant, now: Instant) -> Option<Duration> {
    let deadline = match idle {
        EngineIdle::Indefinite => None,
        EngineIdle::Seconds(seconds) => Some(since + Duration::from_secs(seconds)),
        EngineIdle::Away => {
            let cap = since + crate::app::afk::timer_duration();
            let away = crate::app::afk::until_away().map(|left| now + left);
            Some(away.map_or(cap, |away| away.min(cap)))
        }
    };
    deadline.map(|deadline| deadline.saturating_duration_since(now))
}

/// End the browser processes this thread's environment spawned and drop their records.
///
/// CONTRACT: drains `browser_pids`; running -> `engine_processes::terminate_owned` (verifies image
/// and start time, forgets when gone); not running -> `forget`. Mirrors
/// `src/engines/webview_preview/host.rs::Host::drop` (`end_browsers`).
fn let_go_of_the_browsers(browser_pids: &mut Vec<u32>) {
    for pid in browser_pids.drain(..) {
        if crate::app::engine_processes::is_running(pid) {
            crate::app::engine_processes::terminate_owned(pid);
        } else {
            crate::app::engine_processes::forget(pid);
        }
    }
}

/// Viewer windows handle no messages of their own: `DefWindowProcW` only.
///
/// Caption/buttons and framing belong to the owning pin window; clicks, keys and drags in the
/// document band go to Chromium's child window (module docs).
extern "system" fn window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> windows::Win32::Foundation::LRESULT {
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

fn viewer_thread(commands: Receiver<Command>) {
    let _sta = StaApartment::enter();

    // INVARIANT: a new viewer thread starts with `PLACE_ASKED` clear and `PLACED_BOXES` empty —
    // boxes/flag left by a dead thread aim at windows this thread never made, and a set
    // `PLACE_ASKED` makes `ask_for_a_pass` return `true` without sending.
    PLACE_ASKED.store(false, Ordering::Release);
    if let Ok(mut boxes) = PLACED_BOXES.lock() {
        boxes.clear();
    }

    // Per-thread profile folder `<pid>-pin-<instance>` under the run's profile root: one folder is
    // one browser at a time (`src/engines/webview_preview/environment.rs::a_pins_profile_folder`),
    // and the leading pid lets `remove_profile_for_pid`/`stale_profile_pids` sweep it with the run.
    static INSTANCES: AtomicUsize = AtomicUsize::new(0);
    let instance = INSTANCES.fetch_add(1, Ordering::AcqRel) as u32;
    let folder = crate::engines::webview_preview::a_pins_profile_folder(instance);
    let _ = std::fs::create_dir_all(&folder);

    let mut environment: Option<ICoreWebView2Environment> = None;
    let mut hosts: Vec<Host> = Vec::new();
    let mut warm_since: Option<Instant> = None;
    // Browser PIDs spawned by THIS thread's environment creation (diffed under
    // `ENVIRONMENT_CREATION`, `src/engines/webview_host.rs::create_environment_and_new_browsers`),
    // recorded in `engine_processes` and ended with the environment; never the hover engine's.
    let mut browser_pids: Vec<u32> = Vec::new();

    loop {
        // CONTRACT: with no hosts standing, a kept environment is let go once `warm_expired` says
        // its TTL elapsed; dropping it ends its spawned browsers (`let_go_of_the_browsers`).
        // `warm_since` starts here on first sight; cleared whenever a host stands or env is gone.
        if hosts.is_empty() {
            if environment.is_some() {
                let since = *warm_since.get_or_insert_with(Instant::now);
                if warm_expired(since.elapsed()) {
                    trace("pdf: warm environment let go");
                    environment = None;
                    let_go_of_the_browsers(&mut browser_pids);
                    warm_since = None;
                }
            } else {
                warm_since = None;
            }
        } else {
            warm_since = None;
        }

        // Wait selection: any host not `Life::Suspended` -> `VIEWER_POLL` (message pump needed
        // while arriving/shown); all suspended -> `HIDDEN_VIEWER_POLL`; only a warm environment ->
        // `warm_time_left` deadline (`Command::Wake` re-arms it); `Indefinite` or no environment ->
        // `None` = block in `recv()` until a command.
        let wait = if !hosts.is_empty() {
            // Only `Arriving`/`Shown` hosts need the frame cadence; `Life::Suspended`
            // (hidden/minimized) is on the relaxed clock. `Place`/`Open`/`Wake` wake the channel.
            if hosts.iter().any(|host| host.seat.life != Life::Suspended) {
                Some(VIEWER_POLL)
            } else {
                Some(HIDDEN_VIEWER_POLL)
            }
        } else if environment.is_some() {
            let idle = crate::CONFIG
                .lock()
                .map(|config| config.webview_pdf_idle)
                .unwrap_or(EngineIdle::Away);
            warm_since.and_then(|since| warm_time_left(idle, since, Instant::now()))
        } else {
            None
        };

        let pass_began = Instant::now();

        let received = match wait {
            Some(wait) => commands.recv_timeout(wait),
            None => commands.recv().map_err(|_| RecvTimeoutError::Disconnected),
        };

        match received {
            Ok(Command::Shutdown) => break,
            Ok(Command::Wake) => {}
            Ok(Command::CloseAll) => {
                for host in hosts.iter_mut() {
                    host.close();
                }
            }
            Ok(Command::Release) => {
                for host in hosts.iter_mut() {
                    host.close();
                }
                hosts.clear();
                environment = None;
                warm_since = None;
                let_go_of_the_browsers(&mut browser_pids);
                // `Release` dropped the environment, its spawned browsers and all box state
                // (`PLACE_ASKED`, `PLACED_BOXES`, `STANDING_BOXES`): boxes left in the cells aim at
                // viewers gone with it; the next open publishes fresh ones.
                PLACE_ASKED.store(false, Ordering::Release);
                if let Ok(mut boxes) = PLACED_BOXES.lock() {
                    boxes.clear();
                }
                if let Ok(mut standing) = STANDING_BOXES.lock() {
                    standing.clear();
                }
            }
            Ok(Command::Open {
                path,
                owner,
                area,
                full,
            }) => {
                if shutting_down() {
                    break;
                }

                // ORDER/INVARIANT: when a standing host matches `Seat::a_walk_keeps_it` (same
                // owner, different path, `Life::Shown`, both sides `a_walk_between_documents_keeps_the_viewer`),
                // navigate it (`Host::navigates_to`) instead of creating a viewer: the browser stays
                // up and keeps the old page until the new one commits; otherwise fall through below.
                let stepped = {
                    match hosts
                        .iter_mut()
                        .find(|host| host.seat.a_walk_keeps_it(&path, owner, full))
                    {
                        Some(host) => host.navigates_to(&path),
                        None => false,
                    }
                };

                if !stepped {
                    // INVARIANT: one pin holds one document — close every host of this owner showing
                    // another path (`Seat::replaced_by`) BEFORE creating the incoming one, so two
                    // viewer windows never stand in one band (`Host::close` destroys the window).
                    for host in hosts
                        .iter_mut()
                        .filter(|host| host.seat.replaced_by(&path, owner))
                    {
                        host.close();
                    }
                    hosts.retain(|host| !host.seat.life.is_closed());

                    if environment.is_none() {
                        let deadline = Instant::now() + NAVIGATION_TIMEOUT;
                        let (created, spawned) = create_environment_and_new_browsers(
                            &folder,
                            deadline,
                            BROWSER_ARGUMENTS,
                        );
                        environment = created;

                        if environment.is_none() {
                            trace("pdf: no environment");
                        }

                        for pid in spawned {
                            trace(&format!("pdf: browser {pid}"));
                            engine_processes::record(engine_processes::BROWSER_IMAGE, pid);
                            browser_pids.push(pid);
                        }
                    }

                    let host = environment.as_ref().and_then(|environment| {
                        Host::create(environment, &path, owner, area, full)
                    });

                    if host.is_none() {
                        trace(&format!("pdf: no viewer for {}", path.display()));
                        // CONTRACT: a failed `Host::create` drops this ask (`let_go_of_the_ask`) so
                        // the placement road (`a_placement_is_owed`) asks again; a recorded ask
                        // would stand for a viewer that was never made.
                        if let Ok(mut asked) = ASKED.lock() {
                            let_go_of_the_ask(&mut asked, &path, owner);
                        }
                        // WHY: an environment that could not make a viewer is dropped too — usually
                        // its browser died (suspend/crash) and every later controller request on it
                        // fails, which would leave the placement road re-asking into the same
                        // nothing until the TTL. Dropping it (and its spawned browsers) makes the
                        // next ask create a fresh environment.
                        environment = None;
                        warm_since = None;
                        let_go_of_the_browsers(&mut browser_pids);
                    }

                    if let Some(host) = host {
                        hosts.push(host);
                    }
                }
            }
            // `Command::Place` only wakes `recv_timeout`: boxes travel in `PLACED_BOXES` cells and
            // the pass below drains them (`take_the_boxes`) before settling hosts; this arm is empty.
            Ok(Command::Place) => {}
            Ok(Command::Close { path, owner }) => {
                for host in hosts
                    .iter_mut()
                    .filter(|host| host.seat.owner == owner && host.seat.path == path)
                {
                    host.close();
                }
            }
            Err(RecvTimeoutError::Timeout) => {}
            Err(RecvTimeoutError::Disconnected) => break,
        }

        // ORDER: take up published boxes BEFORE `host.settle()`: a box is the window a hand is
        // carrying and the pin waits on this take (`wait_for_the_take`); settling first would
        // reveal at the old box. Only hosts of that owner are touched; a host not up yet records
        // the box for its reveal (`Host::place` -> `Seat::place`), an up host moves and re-bounds.
        let boxes = take_the_boxes();

        if !boxes.is_empty() {
            note(&format!(
                "pass woke after {:.2}ms with {} box(es)",
                pass_began.elapsed().as_secs_f64() * 1000.0,
                boxes.len()
            ));
        }

        for (owner, area) in &boxes {
            for host in hosts.iter_mut().filter(|host| host.seat.owner == *owner) {
                host.place(*area);
            }
        }

        if !boxes.is_empty() {
            a_box_was_taken();
        }

        for host in &mut hosts {
            host.settle();
        }

        hosts.retain(|host| !host.seat.life.is_closed());

        // Publish where `Life::Shown` hosts stand (`the_boxes_the_viewers_stand_at`): owner +
        // placement area; `a_viewer_stands_at` makes the next identical place a no-op.
        publish_the_standing_boxes(the_boxes_the_viewers_stand_at(&hosts));

        // Publish the settled ownership for paint/placement: `LIVE_OWNERS` = `Life::is_up()`
        // (`Shown | Suspended`), `ARRIVING_OWNERS` = `Life::Arriving`. Each publisher raises the
        // band repaint debt only when its list changed.
        publish_the_live_owners(
            hosts
                .iter()
                .filter(|host| host.seat.life.is_up())
                .map(|host| host.seat.owner)
                .collect(),
        );
        publish_the_arriving_owners(
            hosts
                .iter()
                .filter(|host| host.seat.life.is_arriving())
                .map(|host| host.seat.owner)
                .collect(),
        );

        // Warm-clock start: when the last host has just gone and an environment is kept,
        // `warm_since` starts now (if unset); any standing host resets it to `None`.
        if hosts.is_empty() {
            if environment.is_some() && warm_since.is_none() {
                warm_since = Some(Instant::now());
            }
        } else {
            warm_since = None;
        }

        pump_messages();
    }

    for host in &mut hosts {
        host.close();
    }

    drop(environment);
    let_go_of_the_browsers(&mut browser_pids);

    publish_the_live_owners(Vec::new());
    publish_the_arriving_owners(Vec::new());
}

/// The window a wheel notch over a viewer is posted to: the window under `point` (Chromium's
/// child, which scrolls) when its `GA_ROOT` ancestor has class `VIEWER_CLASS`.
///
/// CONTRACT: lock-free for the wheel hook (`src/shell/wheel_input.rs::wheel_hook_proc`, called
/// per wheel message after `any_viewer_is_up()`): one `WindowFromPoint`, one `GetAncestor(GA_ROOT)`
/// and one class name; no side table. `None` for an invalid or foreign-class window.
pub(crate) fn the_window_under(point: POINT) -> Option<HWND> {
    unsafe {
        let window = WindowFromPoint(point);

        if window.is_invalid() {
            return None;
        }

        let root = GetAncestor(window, GA_ROOT);
        let root = if root.is_invalid() { window } else { root };

        // Chromium's child under the point is the window that scrolls; posting to the viewer
        // container would be a message the browser does not act on.
        class_is_the_viewers(root).then_some(window)
    }
}

unsafe fn class_is_the_viewers(window: HWND) -> bool {
    let mut name = [0u16; 32];
    let len = unsafe { GetClassNameW(window, &mut name) };

    if len <= 0 {
        return false;
    }

    let name = &name[..(len as usize).min(name.len())];

    name == VIEWER_CLASS.as_wide()
}

/// Whether any document viewer is up in this process (`ANY_VIEWER_UP`) or anywhere in the run
/// (`crate::app::seam::a_document_viewer_is_up`, for other processes' hooks).
///
/// Fast path: one atomic read; a desktop with no viewer never makes Win32 calls.
pub(crate) fn any_viewer_is_up() -> bool {
    ANY_VIEWER_UP.load(Ordering::Acquire) || crate::app::seam::a_document_viewer_is_up()
}

/// Whether `window` is a document's: its `GA_ROOT` ancestor has class `VIEWER_CLASS` — the
/// viewer itself or any Chromium child (find box, page, scrollbar; child class irrelevant).
///
/// CONTRACT: false for an invalid HWND or when `!any_viewer_is_up()`; the fast check precedes the
/// two Win32 calls (`GetAncestor`, `GetClassNameW`). Asked by `src/shell/key_input.rs::key_hook_proc`
/// (stand down in a document window), `src/shell/wheel_input.rs::wheel_hook_proc`, the explorer
/// hook's background check (`src/shell/explorer_hook/main_loop.rs`) and the preview loop. App chrome
/// claims input only on its own strips (caption/border/margin);
/// `src/ui/preview_window/pin_input.rs::a_documents_press` applies the same rule to presses via
/// `is_up_for` + `the_documents_area`.
pub(crate) fn a_documents_window(window: HWND) -> bool {
    if window.is_invalid() || !any_viewer_is_up() {
        return false;
    }

    unsafe {
        let root = GetAncestor(window, GA_ROOT);
        let root = if root.is_invalid() { window } else { root };

        class_is_the_viewers(root)
    }
}

/// Post one wheel notch to `window` (Chromium's) at screen point `point`.
///
/// `message` is `WM_MOUSEWHEEL` or `WM_MOUSEHWHEEL` (the hook passes `wparam.0`); `notches` are
/// wheel notches of `WHEEL_DELTA` each. `wparam` carries the signed delta in its high word,
/// `lparam` the screen point (`WM_MOUSEWHEEL` `lParam` is screen, not client). Returns
/// `PostMessageW` success.
pub(crate) fn post_a_notch(window: HWND, message: u32, notches: i32, point: POINT) -> bool {
    let wparam = WPARAM(a_notch_wparam(notches));
    let lparam = LPARAM(a_notch_lparam(point));

    unsafe { PostMessageW(window, message, wparam, lparam).is_ok() }
}

/// `wParam` for a notch message: `notches * WHEEL_DELTA` truncated to `i16` in the high word,
/// low word 0 (`UNIT: signed 16-bit delta, WHEEL_DELTA = 120`).
fn a_notch_wparam(notches: i32) -> usize {
    ((((notches * WHEEL_DELTA as i32) as i16 as u16) as u32) << 16) as usize
}

/// `lParam` for a notch message: low 16 bits `x`, high bits `y` (screen pixels, the
/// `MAKELPARAM(point.x, point.y)` packing).
fn a_notch_lparam(point: POINT) -> isize {
    (point.y as u32 as isize) << 16 | (point.x as u16 as isize)
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::UI::WindowsAndMessaging::WS_CHILD;

    /// Serializes tests that read/write the process-global viewer lists (`LIVE_OWNERS`,
    /// `ARRIVING_OWNERS`, `STANDING_BOXES`, `ASKED`, `PLACED_BOXES`, `ANY_VIEWER_*`).
    static THE_VIEWERS_ROOM: Mutex<()> = Mutex::new(());

    fn the_viewers_room() -> std::sync::MutexGuard<'static, ()> {
        THE_VIEWERS_ROOM
            .lock()
            .unwrap_or_else(|held| held.into_inner())
    }

    /// TTL matrix for `warm_expired_for`/`afk::engine_is_idle`: `Away` = run away OR own warm time
    /// at or over `afk_timer_seconds`; `Seconds(30)` boundaries 29/30; `Seconds(0)` immediate;
    /// `Indefinite` never. Seeds `afk_timer_seconds` = 60 and activity, restores both.
    #[test]
    fn a_warm_environment_is_let_go_by_the_ttl_setting_or_the_away_timer() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let timer = crate::CONFIG
            .lock()
            .map(|config| config.afk_timer_seconds)
            .unwrap_or(crate::config::config::DEFAULT_AFK_TIMER_SECS);
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.afk_timer_seconds = 60;
        }

        crate::app::afk::note_activity();
        assert!(
            !warm_expired_for(EngineIdle::Away, Duration::from_secs(59)),
            "while the user is present and the environment has stood by less than the timer, the default keeps it"
        );
        assert!(
            warm_expired_for(EngineIdle::Away, Duration::from_secs(60)),
            "and the environment's own idle time reaching the away timer ends it"
        );
        crate::app::afk::note_activity_at_tick_ms(
            crate::app::seam::tick_millis().saturating_sub(60_000),
        );
        assert!(
            warm_expired_for(EngineIdle::Away, Duration::ZERO),
            "and the away timer ends it at once"
        );
        assert!(!warm_expired_for(
            EngineIdle::Seconds(30),
            Duration::from_secs(29)
        ));
        assert!(warm_expired_for(
            EngineIdle::Seconds(30),
            Duration::from_secs(30)
        ));
        assert!(
            warm_expired_for(EngineIdle::Seconds(0), Duration::ZERO),
            "Never (0 seconds) drops it as soon as the last viewer closes"
        );
        assert!(
            !warm_expired_for(EngineIdle::Indefinite, Duration::from_secs(86_400)),
            "an indefinite setting keeps it for the life of the run"
        );

        if let Ok(mut config) = crate::CONFIG.lock() {
            config.afk_timer_seconds = timer;
        }
        crate::app::afk::reset_activity_for_test();
    }

    /// `RevealState::navigated(arrived = false, placed)` -> `Close`/`Closed` for either `placed`:
    /// a viewer that never arrived is never Shown (no white window; the pin's frame stays).
    #[test]
    fn a_viewer_that_never_arrives_is_closed_and_never_revealed() {
        for placed in [false, true] {
            let mut life = Life::Arriving;

            assert_eq!(life.navigated(false, placed), Step::Close);
            assert!(life.is_closed());
            assert!(!life.is_up());
        }
    }

    /// `viewer_pdf_for`: a PDF resolves to itself; `.docx`/`.epub`/`.wpd` with no cached whole
    /// artifact resolve to `None` (cache reads only, nothing started); the pin keeps its engine's page.
    #[test]
    fn a_page_resolves_to_itself_and_an_unconverted_document_to_nothing() {
        let page = Path::new("report.pdf");

        assert_eq!(viewer_pdf_for(page), Some(page.to_path_buf()));

        for name in [
            "pin-viewer-unconverted.docx",
            "pin-viewer-unconverted.epub",
            "drawing-pin-viewer-unconverted.wpd",
        ] {
            assert_eq!(
                viewer_pdf_for(Path::new(name)),
                None,
                "{name} holds no cached whole PDF to open"
            );
        }
    }

    /// Minimal one-page PDF that `pdf_preview::page_dimensions` accepts (xref offsets match this
    /// exact byte string), used as a stored whole-document artifact in the tests below.
    const ONE_PAGE_PDF: &str = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /ProcSet [/PDF] >> >>\nendobj\n4 0 obj\n<< /Length 21 >>\nstream\nq 0 0 612 792 re f Q\nendstream\nendobj\nxref\n0 5\n0000000000 65535 f \n0000000009 00000 n \n0000000058 00000 n \n0000000115 00000 n \n0000000235 00000 n \ntrailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n305\n%%EOF\n";

    /// Hover page vs pin whole document (`.wpd` on the LibreOffice list): a hover page under the
    /// plain engine key resolves to `None` and is still owed (`whole_pdf_is_owed`); the `-full`
    /// artifact resolves via `viewer_pdf_for`; a refusal mark under `-full` ends the owing.
    #[test]
    fn a_hover_first_page_is_not_the_whole_document_a_pin_opens() {
        use crate::engines::document_cache;

        // WinRT dimensions probe needs an initialized apartment on this thread (as load workers do).
        crate::readers::pdf_preview::initialize_apartment();

        let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let source = folder.join("pin-viewer-whole-and-first.wpd");
        std::fs::write(&source, b"a document").expect("a written document");

        let libre = OfficeEngine::LibreOffice.as_str();
        let whole = document_cache::whole_engine(libre);

        // Hover page cached under the plain engine key, no `-full` artifact and no refusal: owed,
        // but `viewer_pdf_for` has nothing to open.
        document_cache::store(
            &source,
            libre,
            document_cache::PageKind::Pdf,
            b"%PDF-1.7 a page",
        )
        .expect("a kept hover page");
        assert!(
            whole_pdf_is_owed(&source, true),
            "a ranged hover alone still owes the pin its whole document"
        );
        assert_eq!(
            viewer_pdf_for(&source),
            None,
            "the hover's one page is never opened as the whole document"
        );

        // Whole artifact lands under `-full`: resolves, nothing owed; hover page untouched
        // (`libreoffice_render::rendered_page` accepts both keys).
        let kept = document_cache::store(
            &source,
            &whole,
            document_cache::PageKind::Pdf,
            ONE_PAGE_PDF.as_bytes(),
        )
        .expect("a kept whole document");
        assert_eq!(
            viewer_pdf_for(&source),
            Some(kept.path.clone()),
            "the whole document is the file the viewer is given"
        );
        assert!(
            !whole_pdf_is_owed(&source, true),
            "and a whole document in hand is owed nothing"
        );
        assert!(
            crate::engines::libreoffice_render::rendered_page(&source).is_some(),
            "the hover's page still stands beside it"
        );

        document_cache::forget(&source, &whole);
        document_cache::forget(&source, libre);
        let _ = std::fs::remove_file(&source);

        // Refusal mark under `-full` ends the owing; `viewer_pdf_for` still returns `None` (pin
        // keeps the hover page rather than waiting).
        let refused = folder.join("pin-viewer-whole-refused.wpd");
        std::fs::write(&refused, b"a document").expect("a written document");
        assert!(
            whole_pdf_is_owed(&refused, true),
            "nothing asked for yet is owed"
        );
        document_cache::refuse(&refused, &whole);
        assert!(
            !whole_pdf_is_owed(&refused, true),
            "a whole turns down ends the owing"
        );
        assert_eq!(viewer_pdf_for(&refused), None, "and opens nothing");

        document_cache::forget(&refused, &whole);
        let _ = std::fs::remove_file(&refused);
    }

    /// `whole_pdf_is_owed`, `viewer_pdf_for` and `chromium_draws` follow the pin's own `full` flag,
    /// not `config.pdf_full_mode`: a pin standing whole is owed the conversion at the setting off or
    /// on (`.wpd` on the LibreOffice list); a pin standing as the page is owed nothing.
    ///
    /// Full matrix over engines in force (MicrosoftOffice, LibreOffice, OnlyOffice, ArtCraft for
    /// `.docx`/`.doc`/`.pptx`/`.xlsx`, setting off): owed where `ranges_hover()` or Microsoft
    /// Office's `whole_supported` export; resolved from the engine's own key — ranged engines and
    /// Microsoft Office from `-full`, ONLYOFFICE from its single conversion key; another engine's
    /// artifact never resolves (`microsoft_office` vs `libreoffice-full`). A PDF is owed nothing and
    /// Chromium draws it only in full mode; an unconverted EPUB is owed nothing and resolves `None`.
    #[test]
    fn the_whole_conversion_is_owed_to_the_pins_mode_not_the_settings() {
        use crate::engines::document_cache;

        // `pdf_full_mode`, `office_engine` and the latched engine choice are process-wide; takes
        // the suite room (`src/ui/preview_window/tests.rs::the_room_to_itself`) like other tests
        // that seed the configuration or stand a pin.
        let _room = crate::ui::preview_window::tests::the_room_to_itself();

        // WinRT dimensions probe: a cached whole artifact resolves only if `page_dimensions` can
        // read it (`office_preview::whole_page_for` forgets the unreadable artifact); see
        // `a_hover_first_page_is_not_the_whole_document_a_pin_opens`.
        crate::readers::pdf_preview::initialize_apartment();

        // Seed and restore `pdf_full_mode`/`office_engine` and re-latch: `office_formats::page_engine`
        // reads the latched `office_engine_in_effect`/`office_fallback_in_effect`
        // (`src/formats/libre_formats.rs::an_office_document_is_one_engine_or_the_others` seeds the same pair).
        let (setting_was, engine_was) = {
            let config = crate::CONFIG.lock().expect("the configuration");
            (config.pdf_full_mode, config.office_engine)
        };
        let put = |setting: bool, engine: OfficeEngine| {
            if let Ok(mut config) = crate::CONFIG.lock() {
                config.pdf_full_mode = setting;
                config.office_engine = engine;
            }
            crate::config::config::latch_engines();
        };
        let forget_every_engine = |path: &Path| {
            for engine in [
                OfficeEngine::MicrosoftOffice,
                OfficeEngine::LibreOffice,
                OfficeEngine::OnlyOffice,
                OfficeEngine::WordCraft,
                OfficeEngine::GridCraft,
                OfficeEngine::DeckCraft,
            ] {
                document_cache::forget(path, engine.as_str());
                document_cache::forget(path, &document_cache::whole_engine(engine.as_str()));
            }
        };

        let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // `.wpd` on the LibreOffice list (ranged engine): owed exactly when the pin stands whole,
        // at `pdf_full_mode` off or on.
        let ranged = folder.join("pin-viewer-mode-owed.wpd");
        std::fs::write(&ranged, b"a document").expect("a written document");
        forget_every_engine(&ranged);
        for setting in [false, true] {
            put(setting, engine_was);
            assert!(
                whole_pdf_is_owed(&ranged, true),
                "setting {setting}: a pin standing whole is owed the whole conversion"
            );
            assert!(
                !whole_pdf_is_owed(&ranged, false),
                "setting {setting}: a pin standing as the page is owed nothing"
            );
        }
        forget_every_engine(&ranged);
        let _ = std::fs::remove_file(&ranged);

        // Office families across engines in force, setting off: owed where the engine ranges its
        // hover (`ranges_hover`) or Microsoft Office's `whole_supported` export covers the family;
        // never when the pin stands as the page.
        for name in [
            "mode-owed.docx",
            "mode-owed.doc",
            "mode-owed.pptx",
            "mode-owed.xlsx",
        ] {
            let source = folder.join(name);
            std::fs::write(&source, b"a document").expect("a written document");
            for engine in [
                OfficeEngine::MicrosoftOffice,
                OfficeEngine::LibreOffice,
                OfficeEngine::OnlyOffice,
                OfficeEngine::ArtCraft,
            ] {
                forget_every_engine(&source);
                put(false, engine);
                let in_effect = crate::formats::office_formats::page_engine(&source);
                let ranged = in_effect.is_some_and(|engine| engine.ranges_hover());
                let office_whole = in_effect == Some(OfficeEngine::MicrosoftOffice)
                    && crate::engines::office_render::whole_supported(&source);
                assert_eq!(
                    whole_pdf_is_owed(&source, true),
                    ranged || office_whole,
                    "{name} under {engine:?} (in effect {in_effect:?}), setting off: owed where \
                     the engine ranges its hover or Microsoft Office exports the whole family"
                );
                assert!(
                    !whole_pdf_is_owed(&source, false),
                    "{name} under {engine:?}: a pin standing as the page is owed nothing"
                );

                // Resolution once a whole artifact is cached, per engine in effect.
                match in_effect {
                    Some(OfficeEngine::MicrosoftOffice) => {
                        // Microsoft Office ignores another engine's artifact: LibreOffice's `-full`
                        // PDF does not resolve for it and Chromium does not draw the file.
                        let other =
                            document_cache::whole_engine(OfficeEngine::LibreOffice.as_str());
                        document_cache::store(
                            &source,
                            &other,
                            document_cache::PageKind::Pdf,
                            ONE_PAGE_PDF.as_bytes(),
                        )
                        .expect("a kept whole document");
                        assert_eq!(
                            viewer_pdf_for(&source),
                            None,
                            "{name}: another engine's whole document is not Microsoft Office's"
                        );
                        assert!(
                            !chromium_draws(&source, true),
                            "{name}: and so no mode hands it to Chromium"
                        );

                        if office_whole {
                            let whole = document_cache::whole_engine(
                                OfficeEngine::MicrosoftOffice.as_str(),
                            );
                            let kept = document_cache::store(
                                &source,
                                &whole,
                                document_cache::PageKind::Pdf,
                                ONE_PAGE_PDF.as_bytes(),
                            )
                            .expect("a kept whole document");
                            assert_eq!(
                                viewer_pdf_for(&source),
                                Some(kept.path.clone()),
                                "{name}: Microsoft Office's whole export is the viewer file"
                            );
                            assert!(
                                chromium_draws(&source, true),
                                "{name}: and a pin standing whole hands it to Chromium"
                            );
                            assert!(
                                !chromium_draws(&source, false),
                                "{name}: while a pin standing as the page does not"
                            );
                            assert!(
                                !whole_pdf_is_owed(&source, true),
                                "{name}: and a landed whole export is owed nothing"
                            );
                        } else {
                            assert!(
                                !viewer_pdf_for(&source).is_some(),
                                "{name}: no whole export stays single-page"
                            );
                        }
                    }
                    Some(engine) if engine.ranges_hover() => {
                        let whole = document_cache::whole_engine(engine.as_str());
                        let kept = document_cache::store(
                            &source,
                            &whole,
                            document_cache::PageKind::Pdf,
                            ONE_PAGE_PDF.as_bytes(),
                        )
                        .expect("a kept whole document");
                        assert_eq!(
                            viewer_pdf_for(&source),
                            Some(kept.path.clone()),
                            "{name}: a ranged whole conversion landed is the file the viewer is given"
                        );
                        assert!(
                            chromium_draws(&source, true),
                            "{name}: and a pin standing whole hands it to Chromium, setting off"
                        );
                        assert!(
                            !chromium_draws(&source, false),
                            "{name}: while a pin standing as the page does not"
                        );
                    }
                    Some(OfficeEngine::OnlyOffice) => {
                        // ONLYOFFICE has no page selection: its single conversion is both hover page
                        // and whole (`cli_office_render::rendered_page`), owed nothing.
                        let kept = document_cache::store(
                            &source,
                            OfficeEngine::OnlyOffice.as_str(),
                            document_cache::PageKind::Pdf,
                            ONE_PAGE_PDF.as_bytes(),
                        )
                        .expect("a kept whole document");
                        assert_eq!(
                            viewer_pdf_for(&source),
                            Some(kept.path.clone()),
                            "{name}: ONLYOFFICE's cached conversion is the file the viewer is given"
                        );
                    }
                    _ => {}
                }
            }
            forget_every_engine(&source);
            let _ = std::fs::remove_file(&source);
        }

        // Kinds already whole: a PDF is owed nothing and Chromium draws it only in full mode; an
        // unconverted EPUB is owed nothing and resolves `None`.
        put(false, engine_was);
        let page = Path::new("mode-owed-page.pdf");
        assert!(
            !whole_pdf_is_owed(page, true),
            "a page is owed no conversion"
        );
        assert!(
            chromium_draws(page, true),
            "and a pin standing whole hands a page to Chromium, setting off"
        );
        assert!(
            !chromium_draws(page, false),
            "while a pin standing as the page does not"
        );
        let book = Path::new("mode-owed-book.epub");
        assert!(
            !whole_pdf_is_owed(book, true),
            "a book's conversion is whole already: nothing is owed"
        );
        assert_eq!(
            viewer_pdf_for(book),
            None,
            "and an unconverted book resolves to nothing"
        );

        put(setting_was, engine_was);
    }

    /// `RevealState::navigated(true, placed)`: arrived with no box (`placed == false`) -> `Nothing`,
    /// still `Arriving`; arrived with a box -> `Reveal`/`Shown` once; later calls -> `Nothing`.
    /// (Revealing at the creation box would be a second window beside the pin.)
    #[test]
    fn a_viewer_is_revealed_once_by_a_document_that_arrived_at_a_box() {
        let mut life = Life::Arriving;

        assert_eq!(
            life.navigated(true, false),
            Step::Nothing,
            "a document that arrived with no box of its pin's is not one to show"
        );
        assert!(!life.is_up(), "and it is still arriving");
        assert_eq!(life.navigated(true, true), Step::Reveal);
        assert_eq!(life.navigated(true, true), Step::Nothing);
        assert!(life.is_up());
    }

    /// `a_reveal_must_raise_its_owner` truth table: raise only with autofocus on, ordinary band
    /// (not always-on-top) and the owner not already foreground; otherwise false.
    /// WHY: `MoveFocus` on an inactive host takes nothing, and an ordinary-band pin cannot raise
    /// over the listing without the topmost flip; late reveals (whole conversion still owed) are
    /// the common case.
    #[test]
    fn a_late_reveal_raises_its_owner_before_asking_for_the_caret() {
        assert!(
            a_reveal_must_raise_its_owner(true, false, false),
            "autofocus on, the ordinary band, and the listing in front: raise it"
        );
        assert!(
            !a_reveal_must_raise_its_owner(true, false, true),
            "its pin already the foreground window: nothing to raise"
        );
        assert!(
            !a_reveal_must_raise_its_owner(true, true, false),
            "the topmost band needs no flip to stand over the listing"
        );
        assert!(
            !a_reveal_must_raise_its_owner(false, false, false),
            "with the row off nothing asks for the caret, so nothing raises for it"
        );
    }

    /// `RevealState::settle`: `Shown` + off-screen -> `Suspend`/`Suspended`; `Suspended` + on-screen
    /// -> `Resume`/`Shown`; repeats `Nothing`; `is_up()` stays true while suspended.
    #[test]
    fn a_viewer_the_user_leaves_is_suspended_and_the_one_they_return_to_is_resumed() {
        let mut life = Life::Arriving;
        let _ = life.navigated(true, true);

        assert_eq!(life.settle(false), Step::Suspend);
        assert_eq!(life.settle(false), Step::Nothing);
        assert_eq!(life.settle(true), Step::Resume);
        assert_eq!(life.settle(true), Step::Nothing);
        assert!(life.is_up());
    }

    /// `RevealState`: `Arriving` never suspends (`settle(false)` -> `Nothing`); `closed()` returns
    /// `Close` once from `Suspended` and `Nothing` thereafter, setting `Closed`.
    #[test]
    fn nothing_is_suspended_before_it_is_up_and_a_close_is_owed_once() {
        let mut life = Life::Arriving;
        assert_eq!(life.settle(false), Step::Nothing);

        let mut life = Life::Suspended;
        assert_eq!(life.closed(), Step::Close);
        assert_eq!(life.closed(), Step::Nothing);
        assert!(life.is_closed());
    }

    /// `is_up_for` follows the published `LIVE_OWNERS` list: pins in it are up, a pin with no
    /// viewer or removed from it is not; the empty list also clears `ANY_VIEWER_UP`.
    #[test]
    fn a_viewer_is_up_for_the_pin_that_owns_it_and_for_no_other() {
        let _room = the_viewers_room();
        let (first, second) = (9_100_001, 9_100_002);

        publish_the_live_owners(vec![first, second]);
        assert!(is_up_for(first));
        assert!(is_up_for(second));
        assert!(!is_up_for(9_100_003), "a pin with no viewer of its own");

        // Second pin removed from the live list: `is_up_for(second)` is false while the first
        // stays up — the list is per-pin, not one flag.
        publish_the_live_owners(vec![first]);
        assert!(is_up_for(first));
        assert!(
            !is_up_for(second),
            "a viewer let go of is not up for its pin"
        );

        // Empty list: no pin is up and `ANY_VIEWER_UP` is false (paint fast path).
        publish_the_live_owners(Vec::new());
        assert!(!is_up_for(first));
        assert!(!ANY_VIEWER_UP.load(Ordering::Acquire));
    }

    /// `publish_the_live_owners` raises the band repaint debt only when the list changes: reveal or
    /// close -> one `take_the_band_repaint` true, same list -> false, empty after -> true (the
    /// arriving publisher has the same debt rule). WHY: the pin paints the document's frame on every
    /// road (`crate::ui::preview_window::paint::the_document_holds_the_band`), so only a change in
    /// what stands in the middle of it is a paint owed; a standing viewer asks for none.
    #[test]
    fn a_band_owes_a_paint_when_the_viewer_in_it_comes_or_goes() {
        let _room = the_viewers_room();
        let pin = 9_100_004;

        let _ = take_the_band_repaint();
        publish_the_live_owners(Vec::new());
        assert!(
            !take_the_band_repaint(),
            "a desktop with no viewer in it has changed nothing"
        );

        publish_the_live_owners(vec![pin]);
        assert!(
            take_the_band_repaint(),
            "the document stood up: the frame around it is a paint owed"
        );
        assert!(
            !take_the_band_repaint(),
            "and one paint is the whole of the debt, however often it is asked for"
        );

        publish_the_live_owners(vec![pin]);
        assert!(
            !take_the_band_repaint(),
            "the same viewer standing in the same band is nothing to paint"
        );

        publish_the_live_owners(Vec::new());
        assert!(
            take_the_band_repaint(),
            "and the band is the pin's own again once the document is let go of"
        );
    }

    /// `publish_a_box` replaces one cell per pin (`PLACED_BOXES`), so a drag leaves only its latest
    /// box: three publishes for one pin + one for another -> `take_the_boxes` returns
    /// `[(first, latest), (second, ...)]` in first-seen order and empties the cells.
    #[test]
    fn a_drag_leaves_the_box_the_hand_is_at_now_rather_than_a_backlog() {
        let (first, second) = (9_100_005, 9_100_006);
        let area = |x: i32| Area {
            x,
            y: 40,
            width: 640,
            height: 480,
        };

        // Mirrors `viewer_thread` startup: clear `PLACE_ASKED` and `PLACED_BOXES` before publishing.
        PLACE_ASKED.store(false, Ordering::Release);
        if let Ok(mut boxes) = PLACED_BOXES.lock() {
            boxes.clear();
        }

        // Three boxes for one pin: the cell holds the last (`publish_a_box` replaces by owner).
        publish_a_box(first, area(10));
        publish_a_box(first, area(20));
        publish_a_box(first, area(30));

        // A second pin gets its own cell: moving one pin does not overwrite another's box.
        publish_a_box(second, area(50));

        let taken = take_the_boxes();
        assert_eq!(
            taken,
            vec![(first, area(30)), (second, area(50))],
            "one box per pin, and the one the hand is at now"
        );
        assert!(
            PLACED_BOXES
                .lock()
                .map(|boxes| boxes.is_empty())
                .unwrap_or(false),
            "and taking them up leaves the cells empty"
        );
    }

    /// `a_placement_is_owed` matrix (five states): (1) band is a document's, nothing up/arriving/
    /// asked -> true (ask); (2) viewer arriving or asked -> false; (3) up at the band -> false;
    /// (4) up elsewhere -> true (move); (5) band not a document's -> true when a viewer is up,
    /// arriving or asked (close), else false.
    ///
    /// This is the preview loop's tick question
    /// (`src/ui/preview_window/pin_lifecycle.rs::the_pins_document_is_not_where_it_belongs` /
    /// `place_pinned_siblings`); the pin's own mode arrives as the band bool.
    #[test]
    fn a_band_and_the_document_in_it_are_placed_by_one_question() {
        let _room = the_viewers_room();
        let pin = 9_100_009;
        let area = |x: i32| Area {
            x,
            y: 40,
            width: 640,
            height: 480,
        };
        // `an_ask(asked)`: seed/clear this pin's `ASKED` entry (one viewer owed).
        let an_ask = |asked: bool| {
            if let Ok(mut asks) = ASKED.lock() {
                asks.retain(|(_, owner)| *owner != pin);

                if asked {
                    asks.push((PathBuf::from("a.pdf"), pin));
                }
            }
        };

        an_ask(false);
        publish_the_live_owners(Vec::new());
        publish_the_arriving_owners(Vec::new());
        publish_the_standing_boxes(Vec::new());

        assert!(
            a_placement_is_owed(pin, area(10), true),
            "a band owed a document with none on the screen is a document to ask for"
        );

        // Arriving list word (published by the viewer thread): a viewer on its way answers the
        // ask, so it is not asked for again.
        an_ask(true);
        publish_the_arriving_owners(vec![pin]);
        assert!(
            !a_placement_is_owed(pin, area(10), true),
            "a document already on its way is not asked for twice"
        );

        // Up at `area(10)` -> nothing owed; `area(200)` -> move owed (`a_move_is_owed`).
        an_ask(true);
        publish_the_arriving_owners(Vec::new());
        publish_the_live_owners(vec![pin]);
        publish_the_standing_boxes(vec![(pin, area(10))]);
        assert!(!a_placement_is_owed(pin, area(10), true));
        assert!(
            a_placement_is_owed(pin, area(200), true),
            "a document that stands somewhere else is one to move"
        );

        // Band not a document's (`the_band_is_a_documents == false`): viewer up/ask/arriving ->
        // true (to close; `place_pinned_siblings` calls `close_the_pin`); none -> false.
        assert!(
            a_placement_is_owed(pin, area(10), false),
            "a viewer in a band that is not a document's any more is one to let go of"
        );

        an_ask(false);
        publish_the_live_owners(Vec::new());
        publish_the_arriving_owners(Vec::new());
        publish_the_standing_boxes(Vec::new());
        assert!(
            !a_placement_is_owed(pin, area(10), false),
            "and a band with no document and no ask is a pin with nothing to place"
        );

        an_ask(false);
    }

    /// `a_viewer_stands_at` matches exact `(owner, area)` in `STANDING_BOXES`; only `Life::Shown`
    /// hosts are published by `the_boxes_the_viewers_stand_at`, so a suspended/arriving viewer
    /// stands nowhere and a returning pin is placed again. WHY: a road that places twice for one
    /// rectangle (pin commit + band) would otherwise ask two thread hops; the recorded standing box
    /// answers the second ask with no pass.
    #[test]
    fn a_box_a_viewer_stands_at_is_owed_no_second_move() {
        let pin = 9_100_007;
        let area = |x: i32| Area {
            x,
            y: 40,
            width: 640,
            height: 480,
        };

        let _room = the_viewers_room();
        publish_the_standing_boxes(vec![(pin, area(100))]);
        assert!(a_viewer_stands_at(pin, area(100)));
        assert!(
            !a_viewer_stands_at(pin, area(200)),
            "a box it does not stand at is a move owed"
        );
        assert!(
            !a_viewer_stands_at(9_100_008, area(100)),
            "and one pin's box is no box of another"
        );

        // `the_boxes_the_viewers_stand_at` filter: only `Life::Shown` hosts are published as
        // standing (a suspended viewer hides its window, an arriving one has no visible window
        // yet); this mirrors that filter over `(owner, life)` pairs.
        let seats = [
            (pin, Life::Shown),
            (pin + 1, Life::Suspended),
            (pin + 2, Life::Arriving),
        ];
        let chosen: Vec<(isize, Area)> = seats
            .into_iter()
            .filter(|(_, life)| *life == Life::Shown)
            .map(|(owner, _)| (owner, area(100)))
            .collect();
        assert_eq!(
            chosen,
            vec![(pin, area(100))],
            "only a shown viewer stands somewhere"
        );

        publish_the_standing_boxes(Vec::new());
        assert!(!a_viewer_stands_at(pin, area(100)));
    }

    /// Asks are keyed `(resolved path, owner)`: `the_ask_is_the_first` dedups that exact pair and
    /// pushes otherwise; `let_go_of_the_ask` removes exactly that pair and returns the count left.
    /// Same file for another owner, and another file for the same owner, are distinct asks.
    #[test]
    fn an_ask_is_one_viewer_per_file_per_pin() {
        let mut asks = Vec::new();
        let pdf = Path::new("a.pdf");
        let other = Path::new("b.pdf");

        assert!(the_ask_is_the_first(&mut asks, pdf, 11));
        assert!(
            !the_ask_is_the_first(&mut asks, pdf, 11),
            "one viewer per pin"
        );
        assert!(
            the_ask_is_the_first(&mut asks, pdf, 22),
            "another pin, another viewer"
        );
        assert!(the_ask_is_the_first(&mut asks, other, 11));
        assert_eq!(asks.len(), 3);

        assert_eq!(let_go_of_the_ask(&mut asks, pdf, 11), 2);
        assert!(
            !asks.iter().any(|(path, owner)| path == pdf && *owner == 11),
            "the pin that closed took its own ask"
        );
        assert!(asks.iter().any(|(path, owner)| path == pdf && *owner == 22));

        let_go_of_the_ask(&mut asks, other, 11);
        assert_eq!(
            let_go_of_the_ask(&mut asks, pdf, 22),
            0,
            "the last ask leaves no viewer owed"
        );
    }

    /// `close(path, owner)` resolves `path` via `viewer_pdf_for` first, matching how `open` keys
    /// `ASKED` (on the converted PDF), so a close by the source name — the swap take-down
    /// (`src/ui/preview_window/pin_swap.rs::take_down_pinned_media`) — lets go of the viewer opened
    /// on its artifact. If no ask matches the resolved path (artifact cannot resolve), all of that
    /// owner's asks are dropped and closed instead.
    #[test]
    fn closing_by_the_documents_name_lets_go_of_its_viewer() {
        use crate::engines::document_cache;

        crate::readers::pdf_preview::initialize_apartment();

        let owner = 0xC105E;
        let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let source = folder.join("viewer-close-by-source.wpd");
        std::fs::write(&source, b"a document").expect("a written document");

        let whole = document_cache::whole_engine(OfficeEngine::LibreOffice.as_str());
        let kept = document_cache::store(
            &source,
            &whole,
            document_cache::PageKind::Pdf,
            ONE_PAGE_PDF.as_bytes(),
        )
        .expect("a kept whole document");
        assert_eq!(
            viewer_pdf_for(&source),
            Some(kept.path.clone()),
            "the document resolves to its converted PDF, as at `open`"
        );

        // Ask keyed under the resolved PDF path, as `open` leaves it.
        ASKED
            .lock()
            .expect("the asks")
            .push((kept.path.clone(), owner));

        close(&source, owner);

        let still_asked = ASKED
            .lock()
            .expect("the asks")
            .iter()
            .any(|(_, asked_owner)| *asked_owner == owner);
        assert!(
            !still_asked,
            "closing by the document's name let go of the ask on its PDF"
        );

        // `close` on a path that resolves to no ask (different file, no cached artifact): falls
        // back to dropping this owner's asks whole.
        let gone = folder.join("viewer-close-artifact-gone.wpd");
        std::fs::write(&gone, b"a document").expect("a written document");
        ASKED
            .lock()
            .expect("the asks")
            .push((kept.path.clone(), owner));
        close(&gone, owner);
        let still_asked = ASKED
            .lock()
            .expect("the asks")
            .iter()
            .any(|(_, asked_owner)| *asked_owner == owner);
        assert!(
            !still_asked,
            "and an unresolvable close still lets go of the pin's viewer"
        );

        document_cache::forget(&source, &whole);
        let _ = std::fs::remove_file(&source);
        let _ = std::fs::remove_file(&gone);
    }

    /// `open` refuses when `viewer_pdf_for` returns `None` (unconverted ranged document / cold pin
    /// with no whole artifact yet): returns `false`, records no ask; the placement road retries
    /// once the artifact lands (`a_placement_is_owed`).
    #[test]
    fn nothing_is_opened_without_a_resolved_file() {
        let owner = 0xC105F;
        let source = Path::new("viewer-open-unconverted.wpd");

        assert!(
            !open(
                source,
                owner,
                Area {
                    x: 0,
                    y: 0,
                    width: 100,
                    height: 100,
                },
                true,
            ),
            "an unconverted document opens nothing"
        );
        let asked = ASKED
            .lock()
            .expect("the asks")
            .iter()
            .any(|(_, asked_owner)| *asked_owner == owner);
        assert!(
            !asked,
            "and it leaves no ask behind for the placement road to mistake"
        );
    }

    /// Two PDFs walked in one pin leave one `Seat`, standing at the inset band: the second ask
    /// names the pre-walk band, then the pin publishes the band it now has, so the seat is revealed
    /// there. A walk from a `Shown` seat of the same owner to another Chromium-drawable file in
    /// full mode retargets the same seat to `Arriving` (`Seat::a_walk_keeps_it`/`Host::navigates_to`:
    /// browser navigated, old page stands until commit); a file not Chromium-drawable (`.png`)
    /// replaces the seat via `replaced_by` instead.
    #[test]
    fn a_walk_of_two_pdfs_leaves_one_viewer_in_the_band() {
        let pin = 9_100_011;
        // Band of the file the pin showed, then the band published after the pin took up the new file.
        let the_band_before = Area {
            x: 100,
            y: 140,
            width: 400,
            height: 300,
        };
        let the_inset_band = Area {
            x: 108,
            y: 148,
            width: 384,
            height: 284,
        };

        // Model of `Command::Open` + pass: step the standing seat when `a_walk_keeps_it`; otherwise
        // drop seats `replaced_by` and create one at `area`. Simplified: does not reset
        // `placement.placed()` as `Host::navigates_to` does.
        fn open(seats: &mut Vec<Seat>, path: &str, owner: isize, area: Area) -> bool {
            let stepped = seats
                .iter_mut()
                .find(|seat| seat.a_walk_keeps_it(Path::new(path), owner, true));

            if let Some(seat) = stepped {
                seat.path = PathBuf::from(path);
                seat.arrived = false;
                seat.life = Life::Arriving;
                seat.place(area);
                return true;
            }

            seats.retain(|seat| !seat.replaced_by(Path::new(path), owner));
            seats.push(Seat::create(Path::new(path), owner, area, true));

            false
        }

        // Model of `Host::settle`'s navigation step: mark arrived, feed `navigated(arrived, placed)`.
        fn arrive(seat: &mut Seat) -> Step {
            seat.arrived = true;
            seat.life.navigated(seat.arrived, seat.placement.placed())
        }

        let mut seats = Vec::new();

        // Arrived with `placed == false` (only the creation box): `Nothing`, still `Arriving`, not
        // up; after `place(inset)` -> `Reveal` at the inset band.
        assert!(!open(&mut seats, "a.pdf", pin, the_band_before));
        assert_eq!(
            arrive(&mut seats[0]),
            Step::Nothing,
            "a viewer is never revealed at the rect it was created with"
        );
        assert!(!seats[0].life.is_up());
        seats[0].place(the_inset_band);
        assert_eq!(arrive(&mut seats[0]), Step::Reveal);
        assert_eq!(
            seats[0].placement.area(),
            the_inset_band,
            "the box it arrived at is its pin's"
        );

        // Walk keeps the same seat (len 1), retargets it to `b.pdf`, puts it back `Arriving`; after
        // the new band is placed, arrival reveals it there. (Production `Host::navigates_to`
        // navigates the existing WebView2; the old page stands until commit.)
        assert!(
            open(&mut seats, "b.pdf", pin, the_band_before),
            "a step onto another page is the standing viewer navigated"
        );
        assert_eq!(seats.len(), 1, "and one pin leaves one viewer in the band");
        assert_eq!(seats[0].path, Path::new("b.pdf"));
        assert!(seats[0].life.is_arriving(), "and it is on its way");

        seats[0].place(the_inset_band);
        assert_eq!(arrive(&mut seats[0]), Step::Reveal);
        assert_eq!(
            seats[0].placement.area(),
            the_inset_band,
            "the viewer stands in the band the pin has now"
        );
        assert!(seats[0].life.is_up());

        // `.png` is not Chromium-drawable (`chromium_draws`/`viewer_pdf_for` false): `a_walk_keeps_it`
        // fails and the old seat is replaced by a new one at the ask's band.
        let mut seats = vec![Seat::create(Path::new("b.pdf"), pin, the_inset_band, true)];
        seats[0].life = Life::Shown;
        assert!(!open(&mut seats, "c.png", pin, the_band_before));
        assert_eq!(
            seats.len(),
            1,
            "the file the walk left is gone before this one is made"
        );
        assert_eq!(seats[0].path, Path::new("c.png"));

        // `replaced_by`: same owner + different path only; another pin's seat is never replaced,
        // and the same path is never replaced.
        let other = Seat::create(Path::new("b.pdf"), 9_100_012, the_inset_band, true);
        assert!(!other.replaced_by(Path::new("c.pdf"), pin));
        assert!(!other.replaced_by(Path::new("b.pdf"), other.owner));
        assert!(other.replaced_by(Path::new("c.pdf"), other.owner));
    }

    /// `a_documents_window`: true when `window`'s `GA_ROOT` ancestor has class `VIEWER_CLASS` and
    /// `any_viewer_is_up()`; the child's own class does not matter (Chromium's find box/page/
    /// scrollbar all count). A pin window (`STATIC`), invalid HWND or a desktop with no viewer ->
    /// false.
    #[test]
    fn a_viewer_window_and_its_chromium_child_are_the_documents() {
        use windows::Win32::UI::WindowsAndMessaging::{CreateWindowExW, WS_POPUP};
        let _room = the_viewers_room();
        register_class();

        unsafe {
            // Viewer (`VIEWER_CLASS`) with a `STATIC` child standing in for a Chromium child, and a
            // `STATIC` window standing in for the pin's own.
            let viewer = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                VIEWER_CLASS,
                w!(""),
                WS_POPUP,
                0,
                0,
                320,
                240,
                None,
                None,
                None,
                None,
            )
            .expect("a viewer window");
            let chromium = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                w!("STATIC"),
                w!(""),
                WS_CHILD,
                0,
                0,
                100,
                100,
                viewer,
                None,
                None,
                None,
            )
            .expect("a child of the viewer");
            let pin = CreateWindowExW(
                WINDOW_EX_STYLE(0),
                w!("STATIC"),
                w!(""),
                WS_POPUP,
                0,
                0,
                320,
                240,
                None,
                None,
                None,
                None,
            )
            .expect("a window of the pin's own");

            // No live owner published: neither window is a document's.
            publish_the_live_owners(Vec::new());
            assert!(
                !a_documents_window(viewer),
                "with no viewer up there is no document"
            );
            assert!(!a_documents_window(chromium));

            publish_the_live_owners(vec![9_100_012]);
            assert!(
                a_documents_window(viewer),
                "a viewer's window is the document's"
            );
            assert!(
                a_documents_window(chromium),
                "and Chromium's child of it is the document's too: a key typed into its search box \
                 is a key typed into the document"
            );
            assert!(
                !a_documents_window(pin),
                "a window of the pin's own is the pin's, which is what carries it and resizes it"
            );
            assert!(
                !a_documents_window(HWND::default()),
                "and no window at all is nobody's"
            );

            publish_the_live_owners(Vec::new());

            let _ = DestroyWindow(chromium);
            let _ = DestroyWindow(viewer);
            let _ = DestroyWindow(pin);
        }
    }

    /// Notch packing: `a_notch_wparam` puts signed `notches * WHEEL_DELTA` in the high word
    /// (`>> 16` as `i16`); `a_notch_lparam` puts `point.x` in the low word and `point.y` in the high
    /// word (screen point).
    #[test]
    fn a_notch_carries_its_delta_and_the_point_it_was_turned_at() {
        let point = POINT { x: 300, y: 200 };

        assert_eq!(
            (a_notch_wparam(3) as u32 >> 16) as i16,
            3 * WHEEL_DELTA as i16
        );
        assert_eq!(
            (a_notch_wparam(-1) as u32 >> 16) as i16,
            -(WHEEL_DELTA as i16)
        );

        let packed = a_notch_lparam(point) as u32;
        assert_eq!((packed & 0xffff) as i16, 300);
        assert_eq!((packed >> 16) as i16, 200);
    }

    /// Shutdown latch: with `SHUTTING_DOWN` set, `open` returns `false`, spawns no viewer thread and
    /// records no ask. `shutdown` sets the latch before taking `ENGINE`, so an open racing it sees
    /// the latch (also re-checked under the `ENGINE` lock) and refuses.
    #[test]
    fn a_shutdown_latch_stops_a_late_open() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let owner = 0xC1060;

        SHUTTING_DOWN.store(true, Ordering::SeqCst);
        let opened = open(
            Path::new("shutdown-latch.pdf"),
            owner,
            Area {
                x: 0,
                y: 0,
                width: 100,
                height: 100,
            },
            true,
        );

        assert!(!opened, "an open after shutdown begins is refused");
        assert!(
            ENGINE.lock().ok().is_some_and(|engine| engine.is_none()),
            "no viewer thread is started after shutdown begins"
        );
        assert!(
            ASKED
                .lock()
                .expect("the asks")
                .iter()
                .all(|(_, asked_owner)| *asked_owner != owner),
            "and the refused open leaves no ask behind"
        );

        reset_shutdown_latch_for_test();
        assert!(!shutting_down());
    }

    /// `release` clears `ASKED` and leaves `SHUTTING_DOWN` unset and `ENGINE` `None` (no thread
    /// started from nothing); unlike `shutdown`, it does not latch the run shut.
    #[test]
    fn a_release_clears_the_asks_without_latching_shutdown() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let owner = 0xC1061;

        reset_shutdown_latch_for_test();
        if let Ok(mut asked) = ASKED.lock() {
            asked.push((PathBuf::from("released.pdf"), owner));
        }

        release();

        assert!(ASKED.lock().expect("the asks").is_empty());
        assert!(!shutting_down());
        assert!(
            ENGINE.lock().ok().is_some_and(|engine| engine.is_none()),
            "no viewer thread is begun by a release from nothing"
        );
    }
}
