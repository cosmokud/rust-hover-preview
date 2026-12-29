//! A pinned PDF shown by the viewer the WebView2 runtime already carries.
//!
//! The hover's PDF road reads a raster of page one (`readers::pdf_preview`), and it stays that
//! road: a hover is a card the pointer is on, and one page of it is the whole of what a card can
//! say. A *pin* is the other thing — a document somebody works in — so a pinned PDF is handed to
//! Chromium instead: the runtime's own PDF viewer, pointed at the file itself, which is what makes
//! pages, continuous scroll, zoom, thumbnails, search and text selection Chromium's rather than
//! this app's (see ARCHITECTURE.md, "The two PDF roads").
//!
//! **Shape: one thread, one environment, one controller per viewer.** WebView2 wants the thread that
//! made a controller to keep retrieving messages for it, so every ask about a controller is made
//! here and nowhere else, and the rest of the app talks to this module rather than to a controller.
//! A viewer's window is a plain popup of this app's — no layered surface and no alpha, which is the
//! one visual difference from a picture pin and is deliberate: Chromium's pixels are the window's
//! own, and the Shell's DWM look comes for free. It is *owned* by the pin's window, so it stands
//! above it, is hidden and minimized with it, and needs no placement road of its own beyond the box
//! the pin's content band has.
//!
//! **Nothing here is the hover engine's.** `SHOWING`, `ENGINE_HWND`, `SHOWING_RECT` and
//! `webview_idle` describe the one hover page and are left alone: a PDF pin has its own refcount and
//! its own keep time, `webview_pdf_idle` (`Engine → WebView2 PDF TTL`). The last pin closed closes
//! its controller and host window; the one browser environment stays warm under that setting, so
//! the next Full Mode pin begins without a browser start while it is still kept, and is let go of
//! once the setting's clock runs out (see `warm_expired`).
//!
//! **A viewer that never arrives shows nothing.** The window is created hidden and revealed only
//! when `NavigationCompleted` says the document loaded, so a pin is never a white window: what stands
//! in the band until a page is up is the pin's own frame, and a viewer the engine or the navigation
//! refuses is closed and leaves that frame standing (see `paint::the_document_holds_the_band`). No
//! raster of page one is read for a pin at all — the page is Chromium's to draw, and the decode that
//! filled the band with one was the two-loads flicker a walk read as (see `media_data::a_documents_media`).
//!
//! **And it is revealed at a box that came with it.** The box an ask is made with is the band that
//! stood when the file was picked, and a pin taken up on another file moves its band after that: a
//! document that arrived at the box it was created with is a second window standing beside its pin
//! until the next box change snaps it in. So a viewer is `Arriving` until both the document has
//! arrived *and* a box has been published for its pin since it was created (see `Life::navigated`),
//! and the pin's roads keep publishing one while it is arriving (see `is_arriving_for`).
//!
//! **One pin holds one document, and a walk between two of them is a navigation.** A file asked for
//! in a pin that was showing another *kind* takes the standing viewer down before the new one is
//! made, so a walk of two files can never leave two windows in one band (see `Seat::replaced_by`).
//! Two pages are the other road: the standing browser is navigated onto the file that arrived, and it
//! keeps the page it was showing up until the new one commits — so a step of a walk is one document
//! replacing another rather than a band emptied and filled again (see `Host::navigates_to`, and
//! `a_walk_between_documents_keeps_the_viewer` for the pair the answer is asked of).
//!
//! **And the document holds the caret, because the wheel is the document's.** A viewer is a window
//! the keyboard is not in until something puts it there, and a wheel turned over a window that is
//! not the one the caret is in is delivered elsewhere — so the controller is asked for the focus at
//! the reveal and at every resume (`Host::take_the_caret`), and from then on a notch over the page
//! scrolls it rather than being posted here and there by the seam. The seam's posting is what a
//! desktop without that focus falls back on, and the pin publishes no wheel box of its own for a
//! document at all (see ARCHITECTURE.md, "The two PDF roads").
//!
//! **Two windows, one box, and one frame.** The viewer stands in the band of a window this thread does
//! not own, so nothing but both moves landing inside one frame makes them one window to the eye: a box
//! is published into a cell per pin rather than queued as a command per pointer move (see
//! `PLACED_BOXES`), and a pin whose document is on the screen waits for that box to be taken up before
//! it goes on with the rest of its move (see `place`, `wait_for_the_take`).
//!
//! **And the frame around the document owes a paint the moment the document stands up.** What the pin
//! fills the band with is the document's frame on every road (`paint::the_document_holds_the_band`),
//! but a page *committing* is still a band whose pixels have just changed — and the viewer thread is the
//! one that learns it, and the preview loop's thread the one that paints it (see
//! `the_band_owes_a_repaint`).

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

/// The window class every viewer window is made of. It is asked of the desktop by the wheel seam
/// (see `the_window_under`), which may take no lock, so the answer is a class name rather than a
/// table: one `GetClassNameW` on the root above the point.
const VIEWER_CLASS: PCWSTR = w!("RhpPdfViewer");

/// What the browser is given: the hover engine's promise that nothing a document names is ever
/// fetched — a PDF may name a remote resource as readily as a page may, and this app reads the file
/// under the pointer and nothing else — **not** its `--hide-scrollbars`, which would take the
/// scrollbar out of a document the user is meant to scroll, and a 32 MiB disk cache so a kept
/// viewer's profile folder stays bounded.
const BROWSER_ARGUMENTS: &str =
    "--host-resolver-rules=\"MAP * ~NOTFOUND\" --disk-cache-size=33554432";

/// Whether the placement road writes itself down, which `RHP_PDF_TRACE` asks for.
///
/// **The one question a viewer that tails its pin is answered by** is where the time between the
/// pin's ask and the viewer's `SetWindowPos` went, and the two are a thread apart with a browser
/// between them: the ask, the pass that takes it up, and the two calls that pass makes are each
/// stamped here, so one reproduction reads as a timeline rather than as an argument. The stamp is
/// epoch milliseconds, the clock `pin_trace`'s own file keeps, so the two can be read against each
/// other.
///
/// Nothing is written unless the variable is set, and a run that does not set it pays one read of a
/// `Lazy` at each of those points.
static TRACING: Lazy<bool> = Lazy::new(|| std::env::var_os("RHP_PDF_TRACE").is_some());

/// One line of that timeline, or nothing at all where the run did not ask for one.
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

/// How long a viewer may take to arrive before the pin is read as one that will not: a local PDF
/// through the runtime's own reader is a browser start and a file read, so what is past this is a
/// navigation that is not coming (see `Host::settle`).
const NAVIGATION_TIMEOUT: Duration = Duration::from_secs(15);

/// How often a viewer that is on the screen is polled for its messages: a browser needs the thread
/// that made it to keep retrieving messages, and a document that is being scrolled or drawn is polled
/// at the frame cadence.
const VIEWER_POLL: Duration = Duration::from_millis(5);

/// How often a viewer that is hidden or suspended is polled: it is drawing nothing and its pin is
/// off the screen, so the thread only has to notice the pin coming back — and a placement, open or
/// wake command wakes the channel sooner than this. A quarter of a second is a backoff from the
/// frame cadence rather than a spin: a settled hidden host costs four wakeups a second instead of
/// fifty.
const HIDDEN_VIEWER_POLL: Duration = Duration::from_millis(250);

/// How long the browser is given to answer a suspend before the viewer reads it as having stopped
/// rather than answered (the hover engine's own bound).
const SUSPEND_TIMEOUT: Duration = Duration::from_millis(250);

/// The pins that hold a viewer which is on the screen — revealed, or suspended with its window off
/// it — as the pin windows that own them.
///
/// A set of owners rather than one flag, because two pins are two documents: a pin whose viewer
/// never arrived keeps painting its static raster, and what another pin's live viewer says about
/// that pin's band is nothing at all (see `is_up_for`).
static LIVE_OWNERS: Lazy<Mutex<Vec<isize>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Whether any viewer at all is on the screen, which is the fast path: a paint of a kind that is
/// not a PDF — and of a PDF with no viewer — takes no lock, which is the shape `SHOWING` has for
/// the hover page.
static ANY_VIEWER_UP: AtomicBool = AtomicBool::new(false);

/// The pins whose viewer is still on its way, beside the ones it is up for (see `is_arriving_for`).
static ARRIVING_OWNERS: Lazy<Mutex<Vec<isize>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Whether any viewer at all is still on its way, for the same reason `ANY_VIEWER_UP` exists: a pin
/// that is up and owes nothing pays one read rather than a lock.
static ANY_VIEWER_ARRIVING: AtomicBool = AtomicBool::new(false);

/// Whether a pin's band owes a paint because what stands in it has changed — a document revealed in it,
/// or one let go of — which is the one fact the pin's colour there turns on (see `the_band_owes_a_repaint`).
static BAND_REPAINT_OWED: AtomicBool = AtomicBool::new(false);

/// The box each pin's viewer is **standing at**, as the pass that took it up recorded it.
///
/// It is what makes a placement free where nothing about it has changed: a road that places a box and
/// then places it again — the pin's own commit followed by the band's — would otherwise be two
/// round trips to another thread and two `SetWindowPos` calls for one box. Written by the take-up
/// pass rather than by the caller, because the box a viewer really stands at is the one it was *taken*
/// up at and not the one it was last asked for (see `a_viewer_stands_at`).
static STANDING_BOXES: Lazy<Mutex<Vec<(isize, Area)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// The engine: the thread and the channel into it, begun by the first `open` and kept for the
/// run; the browser environment it holds is let go of after the last viewer under
/// `webview_pdf_idle` (see `viewer_thread`).
static ENGINE: Lazy<Mutex<Option<Engine>>> = Lazy::new(|| Mutex::new(None));

/// Set once `shutdown` has begun: no late `open` may start a viewer thread or a browser behind it.
static SHUTTING_DOWN: AtomicBool = AtomicBool::new(false);

fn shutting_down() -> bool {
    SHUTTING_DOWN.load(Ordering::Acquire)
}

/// Reset the shutdown latch for a test that stands the shutdown up and then lets it go.
#[cfg(test)]
pub(super) fn reset_shutdown_latch_for_test() {
    SHUTTING_DOWN.store(false, Ordering::SeqCst);
}

/// The channel into the viewer thread and the thread's own handle: the browser environment the
/// thread holds is bound by `webview_pdf_idle`, and `shutdown` joins the thread at exit so the
/// browser this app started is closed with the app.
struct Engine {
    sender: Sender<Command>,
    thread: std::thread::JoinHandle<()>,
}

/// The newest box each pin has published for its viewer, and whether a command saying one is owed is
/// already on its way to the thread.
///
/// **One cell per pin rather than a queue, and one command rather than a command per box.** A hand
/// carrying the pin publishes a box per pointer move, and only the box it ends in is one to be in: what
/// a queue of them buys is a viewer that falls further behind the window it stands in for as long as
/// the hand keeps moving, and then goes on moving after the hand has stopped until it has drained —
/// which reads as the document tailing the pin rather than standing in it. The cell is what lets the
/// engine's thread decide how many moves a drag costs, and the flag is what makes a drag of a thousand
/// publishes one command to a thread that is a browser already busy.
static PLACED_BOXES: Lazy<Mutex<Vec<(isize, Area)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Whether a command saying a box is published has been sent and not yet taken up (see `PLACED_BOXES`).
static PLACE_ASKED: AtomicBool = AtomicBool::new(false);

/// How many boxes the viewer thread has taken up, and the signal a pin waits on for one (see
/// `wait_for_the_take`).
///
/// A count rather than a flag, because a hand carrying a pin publishes a box per pointer move and each
/// of them is owed a take-up of its own: a flag would be cleared by the take-up of the box before it,
/// and the pin would be answered for a move that had not been made.
static TAKES: Lazy<(Mutex<u64>, Condvar)> = Lazy::new(|| (Mutex::new(0), Condvar::new()));

/// How long a pin waits for its viewer to take up the box it has just published: a frame of the fastest
/// display this app is likely to meet (240 Hz is 4.17 ms), and never more than one.
///
/// The wait is the pin's own thread — the one that draws it and pumps its window — so it is bounded by
/// what a frame is worth: a viewer in the middle of a navigation may not reach its pass for as long as
/// that takes, and a pin stopped for it would be a window that answers nothing while a browser thinks.
const VIEWER_CATCH_UP: Duration = Duration::from_millis(4);

/// What the app asks of a viewer.
enum Command {
    Open {
        path: PathBuf,
        /// The pin's window as a number: the viewer's owner, and the window whose content band the
        /// viewer fills. A handle rather than the type because this crosses a thread.
        owner: isize,
        area: Area,
        /// The mode this pin stands in (see `open`): carried so a walk asks it of the seat
        /// rather than of the setting, which is only where a pin's mode starts.
        full: bool,
    },
    /// **That a box is published for a viewer, and the box itself travels in the cells beside the
    /// channel**: a drag asks on every pointer move and only the last one is a box to be in (see
    /// `PLACED_BOXES`). The command is the wake and nothing else, so that a pass asleep in `recv_timeout`
    /// takes the newest box up at once rather than at the end of its wait. The owner is carried by the
    /// cell, because two pins are two boxes and a box of one is no box of the other.
    Place,
    /// One pin's viewer for one file, and never another pin's of the same name.
    Close { path: PathBuf, owner: isize },
    /// Let go of every viewer and keep the browser environment: what a pin's end and a run's
    /// teardown ask for, so the browser a Full Mode pin started stays warm under
    /// `webview_pdf_idle` (see `close_all`).
    CloseAll,
    /// Let go of every viewer **and** the browser environment, without ending the thread for the
    /// rest of the run: what a resume from sleep asks for, since the browser does not survive a
    /// suspend in any state worth keeping (see `release`).
    Release,
    /// Look at the kept environment's TTL clock again after a configuration change: the wait is
    /// a deadline rather than a poll, so a setting that moved has to wake the thread to re-arm it.
    Wake,
    /// End the viewer thread and the browser it holds: what the app's exit asks for (see
    /// `shutdown`).
    Shutdown,
}

/// Whether a viewer stands in **this pin's** band, which is what stops that pin painting the raster
/// it still holds underneath it. Asked of the pin window rather than of the app: one pin's live
/// viewer says nothing about another pin's band.
pub(crate) fn is_up_for(owner: isize) -> bool {
    if owner == 0 || !ANY_VIEWER_UP.load(Ordering::Acquire) {
        return false;
    }

    LIVE_OWNERS
        .lock()
        .map(|owners| owners.contains(&owner))
        .unwrap_or(false)
}

/// Publish the pins a viewer is on the screen for. Written by the viewer thread once a pass, in
/// that order — the list first and the fast path after it — so a reader that sees the flag sees a
/// list that already names its own pin.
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
    // And the run's copy of the same answer, for the hooks of the tray's process: a window class
    // is the desktop's own, but this flag is this process's and the hook that reads it is not
    // (see `app::seam::A_DOCUMENT_VIEWER_IS_UP` and `a_documents_window`).
    crate::app::seam::publish_a_document_viewer_is_up(any);

    // **A band whose middle is Chromium's owes a paint the moment a page commits in it.** What the pin
    // fills that band with is the document's frame whatever this list says (see
    // `paint::the_document_holds_the_band`) — what this list changes is which of the browser's windows
    // stands in the middle of it, and a frame drawn before a reveal is a frame with nothing in it that
    // has just become a frame with a page in it, which nothing on the pin's own tick asks for again.
    // So the pass a viewer is revealed in — and the one it is let go of in, where the frame is what is
    // left — is a paint owed to the pin whose answer just changed.
    if changed {
        the_band_owes_a_repaint();
    }
}

/// Owe the pins whose answer changed one paint of their band, and wake the loop that paints them.
///
/// The viewer thread is the one that learns a document has stood up or been let go of, and the preview
/// loop's own thread is the one that paints the frame around it — so the debt is a flag and the wake is
/// the channel's event. A reveal left to the loop's own tick would be a document standing in the white
/// of the page it was taken up with for as long as that tick is away (see `take_the_band_repaint`).
pub(crate) fn the_band_owes_a_repaint() {
    BAND_REPAINT_OWED.store(true, Ordering::Release);
    crate::app::seam::wake_preview_loop();
}

/// Take the band's repaint debt, if one is owed: the preview loop's tick spends it (see
/// `the_band_owes_a_repaint`).
pub(crate) fn take_the_band_repaint() -> bool {
    BAND_REPAINT_OWED.swap(false, Ordering::AcqRel)
}

/// Publish the pins whose viewer has not arrived yet, written the same way and in the same pass as
/// the live list above.
/// **It is what keeps a reveal off a box change the user has to cause**: a pin in this list is one
/// the preview loop publishes a box for on every tick, so the box a document arrives at is the one
/// its pin has now rather than the one the ask was made with (see `is_arriving_for`).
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

    // **And what the band is painted from has changed with it.** A document that has just been asked
    // for is one whose arrival is a frame to paint around once it commits, and a document that arrived
    // is the page the middle of that frame now holds — the same debt `publish_the_live_owners` leaves on
    // its own change (see `is_arriving_for`).
    if changed {
        the_band_owes_a_repaint();
    }
}

/// Whether this pin is still waiting for its viewer, which is what the loop asks before publishing
/// a box for it (see `pin_lifecycle::place_pinned_siblings`).
pub(crate) fn is_arriving_for(owner: isize) -> bool {
    if owner == 0 || !ANY_VIEWER_ARRIVING.load(Ordering::Acquire) {
        return false;
    }

    ARRIVING_OWNERS
        .lock()
        .map(|owners| owners.contains(&owner))
        .unwrap_or(false)
}

/// The asks outstanding, one per file per pin: a viewer is one per pin, and a second ask for the
/// same file in the same pin is nothing. The list is the refcount of viewers — the thread lives
/// for the run once begun, and the browser environment it holds is bound by `webview_pdf_idle`
/// rather than by this list (see `viewer_thread`).
static ASKED: Lazy<Mutex<Vec<(PathBuf, isize)>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Whether this ask is the first for this file in this pin, which is what makes it one owed viewer
/// rather than another placement of the same one (see `open`).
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

/// Let go of this file's ask in this pin, and answer how many asks are left: the same document
/// pinned twice is two viewers, and one pin closing says nothing about the other (see `close`).
fn let_go_of_the_ask(asks: &mut Vec<(PathBuf, isize)>, path: &Path, owner: isize) -> usize {
    asks.retain(|(asked, asked_owner)| !(asked == path && *asked_owner == owner));
    asks.len()
}

/// Ask for a viewer on `path`, in the pin `owner`, at `area`, counting one more viewer owed.
///
/// The ask is taken as soon as there is a thread to take it: what it becomes is a browser start and
/// a navigation, both of which are the viewer thread's and neither of which the caller waits for.
/// A second ask for the file already asked for is nothing at all — the placement road asks on every
/// box change, and a viewer is one thing per pin rather than one per move.
pub(crate) fn open(path: &Path, owner: isize, area: Area, full: bool) -> bool {
    if shutting_down() {
        return false;
    }

    if path.as_os_str().is_empty() || owner == 0 {
        return false;
    }

    // **The file asked for is the file Chromium opens, which is not always the file asked about.**
    // A document an engine converted whole (see `viewer_pdf_for`) is asked for by its source name
    // everywhere in the pin and opened by its cached PDF here, so the ask and the seat are keyed on
    // the resolved file: a walk's navigation then compares resolved files with resolved files.
    //
    // **Nothing is opened where there is no resolved file.** A pin anticipated as a document
    // while its whole conversion is still owed (a cold pin's stand-in) reaches this ask with the
    // document's own name: opening that would hand Chromium the presentation itself, so the ask
    // answers no and leaves no ask behind — the placement road asks again on its tick once the
    // whole document has landed, which is what `a_placement_is_owed` is for (see
    // `whole_pdf_is_owed`).
    let Some(resolved) = viewer_pdf_for(path) else {
        return false;
    };
    let path = resolved.as_path();

    // The placement road asks on every box change, and one pin's placement asks nothing of another
    // pin's file: the pair is what says whether a viewer is owed (see `the_ask_is_the_first`).
    match ASKED.lock() {
        Ok(mut asked) => {
            // **One pin holds one document**, so the ask for the file it was showing is the ask this
            // one replaces: let go of here rather than left behind, where it would be a browser kept
            // alive for a file nothing is showing (see `let_go_of_the_ask`).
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
        // Checked under the lock as well as before it: a shutdown that set its latch while this
        // call waited has already taken the engine, and no thread is spawned after it.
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
        // The viewer thread is gone: a channel with nobody at its end is no engine a later open
        // can reach, so it is let go here and the next open begins another thread.
        engine.take();

        if let Ok(mut asked) = ASKED.lock() {
            let_go_of_the_ask(&mut asked, path, owner);
        }
    }

    taken
}

/// Move **this pin's** viewer to `area` — the pin's content band less the margin the viewer is inset
/// by, which is the whole of what a viewer is placed by. A drag of one pin is no ask at all for the
/// window of another (see `Place`).
///
/// **A box is published for a viewer that is still arriving as well as for one that is up.** The rect
/// a viewer is created with is never the rect it is shown at, so the box that answers an ask is the
/// newest one its pin has rather than the one that came with the ask (see `Seat::place`) — which is why
/// the arriving half is published and not waited on: there is no window on the screen to pair with yet.
///
/// **And a pin whose document is on the screen waits for it to arrive at the box.** The viewer is a
/// window of another thread's, so a box sent to it is a `SetWindowPos` made a thread-hop later, while
/// the pin's own window is put at that box in this one: a viewer that catches up afterwards is seen
/// standing where the pin was, one frame behind the frame the hand is watching — a document tailing the
/// window it stands in rather than being carried with it. What the wait buys is both moves committing
/// in the same frame, which is what makes the two read as one window (see `wait_for_the_take`).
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

    // **A box a viewer already stands at is a box owed nothing.** A road that places and then places
    // again — the pin's own commit at the new box followed by the band's, which is what a centring, a
    // maximize and a step of the walk all do — is otherwise two round trips to another thread and two
    // `SetWindowPos` calls for one rectangle, and the second of them is a frame waited on with nothing
    // to wait for (see `STANDING_BOXES`, `wait_for_the_take`).
    //
    // **The arriving half is never skipped.** A viewer that has not arrived owes a *place* of its own:
    // the box it is created with is the band that stood before its pin was taken up on the file, and a
    // reveal waits for one published since (see `Seat::placed` and `Life::navigated`). So the shortcut
    // is asked only where a window is on the screen already.
    //
    // **And a box already on its way is not a box to skip either**, which is the one case the record
    // of where a viewer stands cannot see: a hand that carries a pin out and back inside one pass has
    // left a box in the cell that is not the one asked for now, and skipping the ask would leave the
    // viewer at the box the hand passed through rather than at the one it came home to.
    if pairing && a_box_is_not_in_flight(owner) && a_viewer_stands_at(owner, area) {
        note("place owed nothing: the viewer stands at that box");
        return;
    }

    // Read before the publish, so that the take the wait is for is one this box is inside of: a take
    // that has already happened is a box carried out before this one was published (see
    // `wait_for_the_take`).
    let taken_before = boxes_taken();

    publish_a_box(owner, area);

    // And a box nothing is going to take up is not a box to wait on: a thread that has gone leaves the
    // channel it was reading alive but deaf, and a pin waiting on it would pay the bound on every step
    // of a drag for a move that is never coming (see `ask_for_a_pass`).
    if ask_for_a_pass() && pairing {
        let caught_up = wait_for_the_take(taken_before);

        note(&format!(
            "place waited {:.2}ms caught_up={}",
            asked_at.elapsed().as_secs_f64() * 1000.0,
            caught_up as u8
        ));
    }
}

/// Whether this pin's viewer is on the screen and stands somewhere other than `area`, which is a move
/// owed rather than one already made (see `a_viewer_stands_at`).
///
/// **It is the question a tick asks, and the whole of what a placement that never reached the take-up
/// is repaired by.** The pin's window and the document standing in it are two windows of two threads,
/// and every road that re-boxes a pin asks their placement separately: a centring, a maximize, a step
/// of a walk and a display change all move the pin's window and then publish the box for the viewer,
/// and each of them is a hop into a thread that may be in the middle of a navigation. A placement that
/// is lost on that road leaves a document standing beside its pin with nothing of the pin's left to ask
/// again — until the next box change, which is the box the hand has to cause.
///
/// Asked of two facts and no window: whether a viewer is up for this pin, and whether the box it stands
/// at is this one. A tick where they agree pays two reads of a list.
///
/// A box still on its way is not asked for again, and that is what keeps the question from being asked
/// on every tick of a thread that is slow to reach its pass: the take-up that carries it out is the
/// answer to this question, so an ask already in the cell is a reason to wait for it rather than a
/// reason to ask a second time (see `a_box_is_not_in_flight`).
pub(crate) fn a_move_is_owed(owner: isize, area: Area) -> bool {
    is_up_for(owner) && a_box_is_not_in_flight(owner) && !a_viewer_stands_at(owner, area)
}

/// Whether this pin's viewer already stands at `area` — the box its last take-up carried out (see
/// `STANDING_BOXES`).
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

/// Whether this pin has no box in the cells waiting to be taken up (see `PLACED_BOXES`).
///
/// A box nothing has taken yet is the viewer still on its way to one, so where a viewer *stands* says
/// nothing about where it is about to be: the shortcut above is only safe over a quiet cell.
fn a_box_is_not_in_flight(owner: isize) -> bool {
    PLACED_BOXES
        .lock()
        .map(|boxes| !boxes.iter().any(|(asked, _)| *asked == owner))
        .unwrap_or(true)
}

/// Publish the boxes the viewers stand at, out of the state the pass that just ran has settled on.
///
/// Written once a pass rather than on each placement, because what a viewer *really* stands at is the
/// box a pass last took it up to and the box it was revealed at — a placement asked for before the
/// document arrived is a box the window was created at and not one it is ever shown at (see
/// `Life::navigated`).
///
/// **A viewer that is not on the screen stands nowhere.** It is suspended with its window hidden (see
/// `suspend`), so a pin brought back up is owed a placement of the box it comes up at — the box it went
/// down in may be another one, and a window put up at a stale box after a display change or a maximize
/// fixed while it was away is a document standing beside its pin.
fn publish_the_standing_boxes(boxes: Vec<(isize, Area)>) {
    if let Ok(mut standing) = STANDING_BOXES.lock() {
        *standing = boxes;
    }
}

/// The boxes of the viewers a pass has just settled: what `publish_the_standing_boxes` is handed (see
/// `a_viewer_stands_at`).
fn the_boxes_the_viewers_stand_at(hosts: &[Host]) -> Vec<(isize, Area)> {
    hosts
        .iter()
        .filter(|host| host.seat.life == Life::Shown)
        .map(|host| (host.seat.owner, host.seat.placement.area()))
        .collect()
}

/// Publish this pin's newest box for the engine's thread to move its viewer into (see `PLACED_BOXES`).
/// The cell is replaced rather than added to, so a hand that has moved a hundred times has left one box.
fn publish_a_box(owner: isize, area: Area) {
    if let Ok(mut boxes) = PLACED_BOXES.lock() {
        match boxes.iter_mut().find(|(asked, _)| *asked == owner) {
            Some(box_) => box_.1 = area,
            None => boxes.push((owner, area)),
        }
    }
}

/// Ask the engine's thread for a pass, once however many boxes have been published, and answer whether one
/// is owed (see `PLACE_ASKED`).
///
/// A send that finds no engine, or one whose thread has gone, is a box nothing will take up, so the flag
/// is given back rather than left owed: a flag left owed is a viewer that stops following the hand for
/// the rest of the run.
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

/// The boxes the engine's thread is to move its viewers into, taken out of the cells whole — the flag
/// released with them, because a flag left owed over an empty cell is a viewer that never moves again.
fn take_the_boxes() -> Vec<(isize, Area)> {
    PLACE_ASKED.store(false, Ordering::Release);

    PLACED_BOXES
        .lock()
        .map(|mut boxes| boxes.drain(..).collect())
        .unwrap_or_default()
}

/// How many boxes the engine's thread has taken up (see `TAKES`).
fn boxes_taken() -> u64 {
    TAKES.0.lock().map(|taken| *taken).unwrap_or(0)
}

/// Note that a box has been taken up, which is what a pin waiting on one is woken for.
fn a_box_was_taken() {
    if let Ok(mut taken) = TAKES.0.lock() {
        *taken += 1;
        TAKES.1.notify_all();
    }
}

/// Wait for the take that carries the box published after `taken_before` was read, and answer whether it
/// came inside `VIEWER_CATCH_UP`.
///
/// **It is the whole of what makes a carried pin and its document one window.** A pinned document is a
/// window of the viewer thread's standing in the band of a window of this thread's, and the two moves
/// are one `SetWindowPos` each: the pin's is made in the pass that asks, and the viewer's is made by the
/// take-up that ask asked for, a thread-hop later. Nothing but both landing before the compositor's own
/// cut makes them travel together, so the pin waits for exactly that take — never for the browser, and
/// never for anything the document is doing.
///
/// Bounded, because this is the pin's thread: a viewer whose browser is busy may not reach its pass
/// inside the bound, and a step that passes without a take is the pair one frame apart for that step
/// rather than a pin stopped.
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

        // A wake at the very end of the bound is a take that did happen: it is read before the bound
        // rather than after it.
        if waited.timed_out() && *taken <= taken_before {
            return false;
        }
    }

    true
}

/// Whether this pin has a viewer owed or standing: an ask is what makes a box meaningful, and an ask
/// outlives the arrival it is about (see `open` and `place`).
fn a_viewer_is_owed(owner: isize) -> bool {
    owner != 0
        && ASKED
            .lock()
            .map(|asked| asked.iter().any(|(_, asked_owner)| *asked_owner == owner))
            .unwrap_or(false)
}

/// Let go of **this pin's** viewer for `path`: its controller and host window close, and the
/// browser environment stays warm under `webview_pdf_idle` until that setting's clock runs out
/// (see `viewer_thread`). The same document pinned twice is two viewers, and one pin closing says
/// nothing about the other (see `Close`).
///
/// **The file is resolved the way `open` resolved it.** An ask is keyed on the file the viewer was
/// opened on — the cached PDF an engine converted, not the document it was converted from — so a
/// close asked for by the document's own name (see `take_down_pinned_media`) is let go of under
/// the resolved name, or it lets go of nothing and leaves the viewer standing over the file that
/// replaced it. Where the resolved artifact is no longer there to resolve to (given up, or past
/// the cache's budget), the owner's asks are let go of whole: one pin holds one document, so the
/// ask that is not this file's name is still this pin's viewer to close.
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

/// Let go of every viewer at once, keeping the browser environment warm under `webview_pdf_idle`:
/// the run is ending, or a pin went away without naming a file, and what the environment's own
/// clock decides is when the browser is let go of (see `viewer_thread`).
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

/// Let go of the kept browser environment and every standing viewer **without latching the engine
/// shut for the rest of the run**: the next PDF pinned begins a fresh environment on the viewer
/// thread, which stays alive for the rest of the run.
///
/// This is what a resume from sleep asks for. The browser does not survive a suspend in any state
/// worth keeping, and the hover engine's own resume release ends every browser child of this
/// process (`webview_preview::release` -> `end_our_browsers`) — a PDF viewer that kept its
/// environment across that would hold a browser that is already gone and fail every controller it
/// tried to make on it until its TTL ran out (for good under `Indefinite`). The asks are cleared
/// too so a pin that still stands re-asks and begins a viewer on the fresh environment.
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
            // The viewer thread is gone (a panic in a browser callback, say): a channel with
            // nobody at its end cannot draw a later document, so the dead engine goes and the
            // next `open` begins another thread rather than failing for the rest of the run.
            if let Ok(mut engine) = ENGINE.lock() {
                *engine = None;
            }
        }
    }
}

/// Wake the viewer thread so it looks at the kept environment's TTL clock again: what a
/// configuration change asks for when a setting that moved — an engine TTL, the away timer — was
/// waiting on a deadline rather than on a poll.
pub(crate) fn wake() {
    let Ok(engine) = ENGINE.lock() else {
        return;
    };

    if let Some(engine) = engine.as_ref() {
        let _ = engine.sender.send(Command::Wake);
    }
}

/// Let the viewer thread go, window, browser and thread together. Called when the app ends, so
/// nothing of the browser outlives the app (see `webview_preview::shutdown`).
pub(crate) fn shutdown() {
    SHUTTING_DOWN.store(true, Ordering::SeqCst);
    let engine = ENGINE.lock().ok().and_then(|mut engine| engine.take());

    if let Some(engine) = engine {
        let _ = engine.sender.send(Command::Shutdown);
        let _ = engine.thread.join();
    }

    // The browser the environment started is the runtime's process rather than one this thread
    // gets to assume about, so any of this process's browsers left behind are ended here as they
    // are by the hover engine's own shutdown.
    crate::app::engine_processes::end_our_browsers();
    crate::engines::webview_preview::remove_profile_for_pid(std::process::id());
}

/// What a viewer is apart from its window: the file it shows, the pin it stands in, the box that pin
/// has published for it, and how far the document has got.
struct Seat {
    path: PathBuf,
    owner: isize,
    /// The pin's own document mode when this seat was asked for (see `Command::Open`): a walk
    /// keeps the viewer only where the pin stands whole on both sides of the step.
    full: bool,
    life: Life,
    placement: PlacementSync,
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

/// One viewer: the seat above, its shared WebView2 host surface, and navigation state.
struct Host {
    seat: Seat,
    surface: WebView2Host,
    deadline: Instant,
    answer: Receiver<bool>,
    navigation: Option<(
        ICoreWebView2NavigationCompletedEventHandler,
        EventRegistrationToken,
    )>,
    suspended: bool,
}

impl Host {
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

        // A suspend that was refused or went unanswered left the flag clear so it is asked again
        // on a later pass, while the pin is still off the screen.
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

        // **A reveal that lands on a pin sitting behind the listing asks for a caret in a
        // window nobody can see, and gets nothing.** `MoveFocus` on an inactive host does
        // not bring it forward, and the ordinary band is the one band Windows will not let a
        // background process raise a window into (`HWND_TOP` is refused to a process that is
        // not in the foreground) — so the pin is put over the listing first, the way the
        // pin's own raise puts it there: the topmost band taken and given straight back
        // leaves it at the front of the ordinary band whatever the foreground lock says, and
        // the foreground is then asked for in case Windows grants it. The late reveal is the
        // ordinary one for a document still owed its whole conversion at the take-up — a
        // deck converted whole arrives long after the press that pinned it, where a cached
        // whole document reveals under that press with the pin already in front.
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

        // The flag is set only when the browser answered that it suspended: a refusal or an
        // unanswered ask is retried on a later pass while the pin stays off the screen.
        match wait_for_suspend(&receiver) {
            Some(true) => {
                // The hidden browser is asked to lower its memory target as well as to stop
                // rendering: a suspended viewer still holds its working set at the normal target
                // while its pin is off the screen.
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

    fn wake(&mut self) {
        // The viewer is about to be put back to work, so its memory target goes back to normal
        // before its window is shown.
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

    fn close(&mut self) {
        if self.seat.life.closed() == Step::Nothing {
            return;
        }

        self.surface.close();
        trace(&format!("pdf: closed {}", self.seat.path.display()));
    }
}

/// Wait for the browser to answer a suspend, pumping the thread's messages while it does.
///
/// Bounded by `SUSPEND_TIMEOUT`, and answered `None` when the browser gave nothing inside the
/// bound or the queue is gone.
fn wait_for_suspend(receiver: &Receiver<bool>) -> Option<bool> {
    const SUSPEND_TIMER: usize = 2;

    pump_until(SUSPEND_TIMEOUT, SUSPEND_TIMER, || receiver.try_recv().ok()).ok()
}

/// The browser's own furniture for a document to be worked in: the developer tools, the status bar
/// and the messages a page could reach this app's threads through are all taken away, and nothing
/// else is. The context menu, the accelerators (`Ctrl+F`, `Ctrl+wheel`, `Ctrl+C`) and the zoom stay
/// Chromium's, because the whole point of this road is that the document is used as a document (see
/// the module docs).
fn configure(webview: &ICoreWebView2) {
    unsafe {
        if let Ok(settings) = webview.Settings() {
            let _ = settings.SetAreDevToolsEnabled(false);
            let _ = settings.SetIsStatusBarEnabled(false);
            let _ = settings.SetIsWebMessageEnabled(false);
        }
    }
}

/// Whether a reveal that asks for the caret must first put its owner in front of the
/// listing: the row is on, the pin stands in the ordinary band rather than the topmost
/// one (which nothing can cover), and the foreground window is not the pin's (see
/// `Host::take_the_caret`).
fn a_reveal_must_raise_its_owner(
    autofocus: bool,
    always_on_top: bool,
    owner_is_the_foreground: bool,
) -> bool {
    autofocus && !always_on_top && !owner_is_the_foreground
}

/// Whether a pin stands in the topmost band — `Pin Mode → Always On Top` (see
/// `DEFAULT_PIN_ALWAYS_ON_TOP`), read the way `pdf_autofocus` is read.
fn pin_always_on_top() -> bool {
    crate::ui::preview_window::pin_always_on_top()
}

/// Whether a pinned document's viewer takes the caret as it is revealed — `Preview Settings → Document →
/// Pin Mode → Get Focused`, on where the app starts (see `DEFAULT_PDF_AUTOFOCUS`).
///
/// Read where a viewer is revealed and where one is resumed, and nowhere else: it is a question about
/// the keyboard of a window that is about to be put on the screen, so a row moved while a viewer is
/// up is answered by the next reveal rather than by this one.
pub(crate) fn pdf_autofocus() -> bool {
    crate::CONFIG
        .lock()
        .map(|config| config.pdf_autofocus)
        .unwrap_or(true)
}

/// Whether a walk from the document a pin is showing to the document it is about to show is a
/// navigation of the browser standing in the band rather than a browser taken down and another
/// begun — which is the whole of what makes a step of a walk read as one document replacing another
/// rather than as a band emptied and filled again (see `Host::navigates_to`).
///
/// **Both files, and both modes.** The viewer is kept only where the *next* file is one this app hands to
/// Chromium and the one it is showing is one too, in the pin's own mode on both sides of the
/// step: a step off a document onto a picture is a browser that has to go, and the file arriving is
/// the pin's own window from there. A band that is not a document's at all (the pin standing as the
/// page) holds no viewer for a walk to keep.
pub(crate) fn a_walk_between_documents_keeps_the_viewer(
    showing: &Path,
    coming: &Path,
    showing_full: bool,
    coming_full: bool,
) -> bool {
    chromium_draws(showing, showing_full) && chromium_draws(coming, coming_full)
}

/// The file Chromium is given for `path`, where this app hands a pin to its viewer: the file
/// itself for a page, and the whole-document PDF an engine already cached for a document or a
/// book one converted. Nothing is started and nothing is waited on here — the answer is a read
/// of the document cache, so a file whose conversion has not landed answers `None` and is pinned
/// the way it was pinned before this road existed (its engine's one page, drawn here).
///
/// Only engines that convert whole are asked: LibreOffice and the command-line converters
/// (ONLYOFFICE and the ArtCraft trio) for an Office document, LibreOffice for its own list,
/// and the book engine for a book. Microsoft Office is asked for Word, Excel and PowerPoint,
/// whose tier exports the whole document under the `-full` name for a pin (Excel through its
/// print pipeline). A page another engine drew is never opened as this engine's work, so an
/// Office document in Microsoft Office's hands answers `None` where only another engine's
/// converted PDF sits in the cache.
///
/// **An engine whose hover is a ranged first page resolves its whole document, not its
/// hover.** LibreOffice and the ArtCraft trio convert a first page for a hover and keep the
/// whole document apart under the `-full` name (see `document_cache::whole_engine`), so the
/// hover's artifact — one page, however whole-looking it is — is never the file Chromium is
/// given: a pin of a document whose whole conversion has not landed answers `None` here and
/// stands on the hover's page while it is waited for (see `whole_pdf_is_owed`).
pub(crate) fn viewer_pdf_for(path: &Path) -> Option<PathBuf> {
    if crate::readers::pdf_preview::is_pdf_file(path) {
        return Some(path.to_path_buf());
    }

    if let Some(engine) = office_formats::page_engine(path) {
        return match engine {
            // Microsoft Office exports a whole document for a pin for every family it draws:
            // the `-full` artifact is the only one its pins may open.
            OfficeEngine::MicrosoftOffice => crate::engines::office_render::whole_supported(path)
                .then(|| office_preview::whole_page_for(path, engine))
                .flatten(),
            // An engine whose hover is one ranged page: the whole document, kept apart under
            // the `-full` name, is the only artifact a pin may open.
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

/// The engine whose whole document a pin of `path` opens in the viewer: one whose hover
/// is a ranged first page and keeps the whole apart under `-full` (LibreOffice and the
/// ArtCraft trio for an Office document, LibreOffice for its own lists), or Microsoft
/// Office for an Office document (whose tier exports the whole document under the same
/// `-full` name on pin demand for Word, Excel and PowerPoint). Nothing for ONLYOFFICE,
/// whose one conversion is already whole, or a book, whose conversion is whole already.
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

/// Whether the whole document under the `-full` name is there, asked at the header only:
/// what a wait polls (see `whole_pdf_is_owed`), where a dimensions parse per poll is a price
/// nothing reads — the document is read for real where the viewer is asked for it
/// (`viewer_pdf_for`).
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

/// Whether the whole conversion for `path` was turned down: the mark under the `-full` name,
/// which is what ends a pin's wait for it with the hover's page standing (see
/// `whole_pdf_is_owed`).
fn whole_pdf_was_refused(path: &Path, engine: OfficeEngine) -> bool {
    match engine {
        OfficeEngine::MicrosoftOffice => crate::engines::office_render::whole_refused(path),
        OfficeEngine::LibreOffice => crate::engines::libreoffice_render::whole_refused(path),
        engine if engine.is_cli() => crate::engines::cli_office_render::whole_refused(path, engine),
        _ => false,
    }
}

/// Whether a pin of `path` is still owed the whole document: `full` — the mode that pin
/// itself stands in, which is the setting at its take-up and its menu's to turn over since
/// (see `the_pinned_document_is_full`) — a ranged engine draws the file, and its whole
/// conversion is neither landed nor turned down. Asked with the pin's mode rather than the
/// setting's, so a pin switched whole from its own menu commissions the conversion it is
/// owed however the setting stands, and one switched back to the page does not wait on one.
///
/// This is the wait behind a pin of such a file — a settled take-up stands on the hover's
/// first page, a cold pin or a walk stands on what it had, and the whole conversion runs
/// behind the pin load until this answers no (see `pin_media_load`): landed, the pin swaps
/// its page for the document in one step; turned down, it keeps the page and the wait comes
/// down, because a document whose whole conversion failed is still a document the hover
/// could show.
pub(crate) fn whole_pdf_is_owed(path: &Path, full: bool) -> bool {
    full && whole_conversion_engine_for(path).is_some_and(|engine| {
        if engine == OfficeEngine::MicrosoftOffice && !crate::engines::office_render::enabled() {
            return false;
        }
        !whole_pdf_is_present(path, engine) && !whole_pdf_was_refused(path, engine)
    })
}

/// Ask the engine for the whole document for `path`, where a pin is owed one
/// (see `whole_pdf_is_owed`): the conversion runs on the engine's own thread, and a whole
/// already landed or already turned down asks for nothing.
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

/// Whether this file is one a pin hands to Chromium's viewer: a file `viewer_pdf_for` resolves,
/// and `full` — the pin's own mode, the setting at its take-up and its menu's to turn over
/// since. Asked with the pin's mode rather than the setting's, so a pin switched whole from
/// its own menu walks as a reader however the setting stands.
///
/// Read where a walk asks whether its browser is kept, on the viewer thread, which is the
/// road that has no pin of its own to ask: the mode travels with the ask (`Command::Open`)
/// and stands on the seat it made.
pub(crate) fn chromium_draws(path: &Path, full: bool) -> bool {
    full && viewer_pdf_for(path).is_some()
}

/// Whether a placement is owed for this pin's band rather than one already made — the one question the
/// preview loop's tick asks of a pinned document (see `place_pinned_siblings`).
///
/// Three answers in one, because they are three states of the same pair:
///
/// * **The band is not a document's** (the pin's own mode says the page, or the file is not a page): a
///   viewer standing in it, or one on its way, is a document to let go of (`close_the_pin`).
/// * **The band is a document's and one stands in it**: a move is owed where it stands somewhere other
///   than the band (see `a_move_is_owed`).
/// * **The band is a document's and nothing stands in it**: a document to ask for, unless one is
///   already on its way — a viewer arriving and a viewer asked for are both a document that is coming,
///   and asking again would be a second browser for the same band.
///
/// Asked of four published lists and no window, so a tick where the answer is no pays a handful of
/// reads.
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

/// Let go of every document this pin holds or is owed, and answer nothing: one close per file the pin
/// asked for, which is one for a pin (see `close`). The browser environment stays warm under
/// `webview_pdf_idle` when the last viewer has gone (see `viewer_thread`).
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

/// Whether an environment kept after its last viewer has been warm as long as `Engine → WebView2
/// PDF TTL` says.
///
/// The clock is the setting's own answer through the shared [`crate::app::afk::engine_is_idle`],
/// read from the configuration each time so a changed time applies to the environment already
/// kept: `Away` is the run's last hover/preview/pin activity (`app::afk`) or the environment's
/// own idle time reaching that timer, a time counts from the last viewer closing, and `Indefinite`
/// keeps the environment for the life of the run.
fn warm_expired_for(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
}

/// [`warm_expired_for`] of the setting in force.
fn warm_expired(idle_for: Duration) -> bool {
    let idle = crate::CONFIG
        .lock()
        .map(|config| config.webview_pdf_idle)
        .unwrap_or(EngineIdle::Away);

    warm_expired_for(idle, idle_for)
}

/// How long until the kept environment is due to be let go, or `None` when its setting keeps it
/// until a command comes for it: `Indefinite` never expires, while `Seconds` counts from the last
/// viewer closing and `Away` is whichever comes first of the run going away and the environment
/// itself having stayed warm for the away timer (see `warm_expired_for`).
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

/// Let go of the browsers the kept environment brought up: dropping the environment usually takes
/// the browser with it, and one that does not is still a process this app started and recorded, so
/// it is ended here and its record dropped (see `webview_preview::host`'s own drop).
fn let_go_of_the_browsers(browser_pids: &mut Vec<u32>) {
    for pid in browser_pids.drain(..) {
        if crate::app::engine_processes::is_running(pid) {
            crate::app::engine_processes::terminate_owned(pid);
        } else {
            crate::app::engine_processes::forget(pid);
        }
    }
}

/// A viewer window answers nothing of its own: the pin that owns it is the window with the buttons,
/// and every click, key and drag inside the document is Chromium's (see the module docs).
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

    // **No box is owed by a thread only just begun.** Whatever was published before this thread existed
    // aimed at windows it has never made, and a flag left set by a thread that has gone would stop the
    // next box from being asked for at all (see `PLACE_ASKED`).
    PLACE_ASKED.store(false, Ordering::Release);
    if let Ok(mut boxes) = PLACED_BOXES.lock() {
        boxes.clear();
    }

    // A folder of its own for this thread, beside the hover engine's: one folder is one browser at a
    // time, and a viewer begun while the last one is still closing is a second browser (see
    // `webview_preview::user_data_folder`). The run's number is the name it begins with, so the
    // sweep that ends a crashed run's browsers and clears its folders reaches it either way.
    static INSTANCES: AtomicUsize = AtomicUsize::new(0);
    let instance = INSTANCES.fetch_add(1, Ordering::AcqRel) as u32;
    let folder = crate::engines::webview_preview::a_pins_profile_folder(instance);
    let _ = std::fs::create_dir_all(&folder);

    let mut environment: Option<ICoreWebView2Environment> = None;
    let mut hosts: Vec<Host> = Vec::new();
    let mut warm_since: Option<Instant> = None;
    // The browser processes this thread's environment started, and only those: the hover engine's
    // browser is a different one and is not this thread's to end (see `new_browser_pids`).
    let mut browser_pids: Vec<u32> = Vec::new();

    loop {
        // **A kept environment is let go of by its own clock.** With no viewer standing the browser
        // environment stays warm under `webview_pdf_idle` — every controller and window has already
        // closed with its pin — and once the setting's clock runs out it is dropped so the browser
        // behind it ends (see `warm_expired`).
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

        // While a document is up the thread polls, because a browser needs the thread that made it
        // to keep retrieving messages — at the frame cadence while a viewer is on screen, and at a
        // relaxed one while every host is hidden or suspended. While only an environment is kept
        // the wait runs to its own TTL deadline, and with no deadline (an indefinite setting) or
        // nothing open the thread sleeps on its channel until a command wakes it.
        let wait = if !hosts.is_empty() {
            // Only a viewer that is arriving or shown is polled at the frame cadence; one
            // suspended or hidden behind its pin is on the relaxed clock, and a placement or open
            // command wakes the thread sooner when the pin comes back.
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
                // A box or a standing place left from the environment that has gone belongs to
                // no viewer the next one will make: the next open publishes its own.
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

                // **A walk between two documents is a navigation rather than a newborn viewer.** The
                // standing browser is stepped onto the file that arrived and the band is never empty
                // in between: what the pin shows while the next page comes is the page before it (see
                // `Host::navigates_to` and `a_walk_between_documents_keeps_the_viewer`). Every other
                // ask is the road it always was — the pin's other document goes before this one is
                // made (see `Seat::replaced_by`).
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
                    // **The pin's other document goes before this one is made.** A walk asks for the
                    // file it steps onto in the pin that was showing the file it stepped off, and one
                    // pin holds one document: the outgoing window is destroyed here, before the
                    // incoming one exists to be revealed, so a walk can never leave two windows
                    // standing in one band (see `Seat::replaced_by` and `Command::Close`).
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
                        // A transient failure must not blank the pin for good: drop the ask so
                        // the placement road asks again rather than a recorded ask standing for
                        // a viewer that was never made.
                        if let Ok(mut asked) = ASKED.lock() {
                            let_go_of_the_ask(&mut asked, &path, owner);
                        }
                        // **And an environment that could not make a viewer is let go with it.**
                        // The usual cause is a browser that has died (a suspend, a crash), and an
                        // environment over a dead browser refuses every controller asked of it:
                        // keeping it would leave the placement road asking again into the same
                        // nothing until the TTL ran out. Dropping it makes the next ask begin a
                        // fresh browser.
                        environment = None;
                        warm_since = None;
                        let_go_of_the_browsers(&mut browser_pids);
                    }

                    if let Some(host) = host {
                        hosts.push(host);
                    }
                }
            }
            // The box travels in the cells beside the channel rather than in the command, so this arm
            // has nothing of its own to say: the command's whole job is to bring back the wait
            // `recv_timeout` is in, and the pass below takes every cell up with the rest of its work
            // (see `take_the_boxes`).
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

        // **A box published while this pass was asleep is taken up before anything else the pass owes.**
        // It is the window a hand is carrying, and the pin that published it is waiting on this take
        // (see `wait_for_the_take`): a placement made after a navigation has been begun is a placement
        // made a document late, and one made after the pass's own settlement is a frame late. Only the
        // pin the box belongs to is moved — a drag of one pin is no box of another — and an arriving
        // viewer is given the box rather than moved to it (see `Seat::place`).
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

        // What the viewers stand at, out of the state this pass has settled on: a box already taken up
        // is a box the next one asked for is owed nothing for (see `a_viewer_stands_at`).
        publish_the_standing_boxes(the_boxes_the_viewers_stand_at(&hosts));

        // What the paint and placement roads read, published from the state the pass just settled:
        // the pins whose documents are on the screen and the pins still waiting for one, and no
        // others.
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

        // **The clock a kept environment is counted by starts when its last viewer goes.** A pass
        // with a viewer standing clears it; one that has just let the last host go sets it here,
        // where the host list has been settled for this pass.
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

/// The window a notch over a viewer is posted to: Chromium's own child of it, or the viewer window
/// itself where the point is on its furniture.
///
/// Asked by the wheel hook, which may take no lock and runs for every wheel message on the desktop:
/// the answer is one `WindowFromPoint`, one `GetAncestor` and one class name, and nothing is kept in
/// a table this side would have to be told about. A window of another class is three calls and a
/// comparison, which is what a notch over anything else costs.
pub(crate) fn the_window_under(point: POINT) -> Option<HWND> {
    unsafe {
        let window = WindowFromPoint(point);

        if window.is_invalid() {
            return None;
        }

        let root = GetAncestor(window, GA_ROOT);
        let root = if root.is_invalid() { window } else { root };

        // Chromium's child is the window that scrolls: a notch posted to the container would be a
        // message nobody in the browser is listening for.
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

/// Whether any document viewer is standing, in this process or in another viewer of the run: one
/// atomic read before the window calls a hook would otherwise make for every desktop event.
pub(crate) fn any_viewer_is_up() -> bool {
    ANY_VIEWER_UP.load(Ordering::Acquire) || crate::app::seam::a_document_viewer_is_up()
}

/// Whether `window` is a document's: a viewer's own window, or Chromium's child of one.
///
/// **The root above the window is what answers it.** Chromium's furniture — the find box, the page,
/// the scrollbar — is a tree of children whose classes are Chromium's, and a child of a viewer is the
/// document's exactly as the viewer is. So a key typed into a document's search box, and a press
/// anywhere in the document, are answered by the browser and claimed by nothing of this app's: our
/// chrome claims input only on its own strips, the caption row and the frame margin (see
/// `key_input::key_hook_proc` and `pin_input::press_the_pin`).
///
/// One atomic read before the two calls, because it is asked for every key typed on the desktop, and
/// the calls are what a desktop with no live viewer never pays for.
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

/// Post one wheel notch to `window`, which is Chromium's, at `point` in screen coordinates.
///
/// The message is the one Windows would have handed the viewer had the keyboard been in it: a notch
/// is `WHEEL_DELTA` a line, and the point is in the message because that is what the document
/// scrolls under (`WM_MOUSEWHEEL`'s `lParam` is screen, not client). `message` is either wheel: a
/// document may be scrolled either way, and both are named here rather than by the caller.
pub(crate) fn post_a_notch(window: HWND, message: u32, notches: i32, point: POINT) -> bool {
    let wparam = WPARAM(a_notch_wparam(notches));
    let lparam = LPARAM(a_notch_lparam(point));

    unsafe { PostMessageW(window, message, wparam, lparam).is_ok() }
}

/// The delta a notch message carries, in the high word: what Windows itself puts there.
fn a_notch_wparam(notches: i32) -> usize {
    ((((notches * WHEEL_DELTA as i32) as i16 as u16) as u32) << 16) as usize
}

/// The screen point a notch message carries, in the packed form Windows uses.
fn a_notch_lparam(point: POINT) -> isize {
    (point.y as u32 as isize) << 16 | (point.x as u16 as isize)
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::UI::WindowsAndMessaging::WS_CHILD;

    /// The viewers' published lists are one set for the whole process, so the tests that write them
    /// run one at a time (see `publish_the_live_owners`).
    static THE_VIEWERS_ROOM: Mutex<()> = Mutex::new(());

    fn the_viewers_room() -> std::sync::MutexGuard<'static, ()> {
        THE_VIEWERS_ROOM
            .lock()
            .unwrap_or_else(|held| held.into_inner())
    }

    /// The kept browser environment is let go of by `Engine → WebView2 PDF TTL`: `Away` follows
    /// the run's activity or the environment's own idle time reaching the away timer, a time
    /// counts from the last viewer closing, `Never (0 seconds)` drops it straight away, and
    /// `Indefinite` never lets go.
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

    /// The road a pin's PDF is on may not become a white window: a viewer that never arrived is
    /// closed, and the pin's static raster is what stays on screen — with or without a box of its
    /// pin's in hand.
    #[test]
    fn a_viewer_that_never_arrives_is_closed_and_never_revealed() {
        for placed in [false, true] {
            let mut life = Life::Arriving;

            assert_eq!(life.navigated(false, placed), Step::Close);
            assert!(life.is_closed());
            assert!(!life.is_up());
        }
    }

    /// A page resolves to itself, and a document or a book nothing has converted yet resolves
    /// to nothing: the resolver starts nothing, so the second answer is a cache that holds no
    /// whole PDF for the file under either name — the pin then stays on its engine's one page.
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

    /// A one-page PDF a dimensions probe can read: what a stored whole document is made of
    /// in the test below, whose xref offsets are this byte string's own.
    const ONE_PAGE_PDF: &str = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /ProcSet [/PDF] >> >>\nendobj\n4 0 obj\n<< /Length 21 >>\nstream\nq 0 0 612 792 re f Q\nendstream\nendobj\nxref\n0 5\n0000000000 65535 f \n0000000009 00000 n \n0000000058 00000 n \n0000000115 00000 n \n0000000235 00000 n \ntrailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n305\n%%EOF\n";

    /// A hover's first page is never the whole document a pin opens: where an engine ranges
    /// its hover, the resolver asks the `-full` artifact only, a hover page alone in the
    /// cache resolves to nothing (the pin stands on that page and is owed the whole
    /// conversion), and the whole conversion landed — or turned down — ends the owing.
    #[test]
    fn a_hover_first_page_is_not_the_whole_document_a_pin_opens() {
        use crate::engines::document_cache;

        // The dimensions probe is WinRT, which this thread takes the way a loader does.
        crate::readers::pdf_preview::initialize_apartment();

        let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let source = folder.join("pin-viewer-whole-and-first.wpd");
        std::fs::write(&source, b"a document").expect("a written document");

        let libre = OfficeEngine::LibreOffice.as_str();
        let whole = document_cache::whole_engine(libre);

        // The hover's page is in hand and the whole conversion has not been asked for: the
        // pin is owed it, and the resolver holds nothing to open.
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

        // The whole conversion lands: the resolver answers it, and nothing is owed. The
        // hover's page beside it is untouched — it is what a hover reads.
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

        // Turned down, the owing ends the same way: a pin told the whole conversion is not
        // coming keeps the hover's page rather than waiting on it for good.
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

    /// The whole conversion is owed to the pin's own mode, however the setting stands: with
    /// `Document → Pin Mode → Full Mode` off a pin switched whole from its own menu is owed
    /// the conversion its viewer will open, and with it on a pin switched back to the page
    /// is owed nothing — for a ranged LibreOffice or ArtCraft document (`.docx`, `.doc`,
    /// `.pptx`, `.xlsx` and the render engine's own list alike) exactly as for a page.
    ///
    /// What a kind resolves to once the whole conversion has landed is per kind and is the
    /// rest of the matrix: a ranged engine's whole document under the `-full` name, a
    /// cached-whole engine's (ONLYOFFICE's one conversion, a book engine's) under its own,
    /// a page to itself — and Microsoft Office, whose tier exports one page by design, to
    /// nothing in either mode, so a pin standing whole on such a document holds its flag
    /// and its menu row and no viewer, exactly as it does with the setting on.
    #[test]
    fn the_whole_conversion_is_owed_to_the_pins_mode_not_the_settings() {
        use crate::engines::document_cache;

        // The choice and the setting this test seeds are process-wide ones other tests
        // read — the latched engine choice above all — so it takes the suite's room like
        // the window tests that seed them do: one at a time with every test that stands a
        // pin or seeds the configuration (see `preview_window::tests::the_room_to_itself`).
        let _room = crate::ui::preview_window::tests::the_room_to_itself();

        // The dimensions probe is WinRT, which this thread takes the way a loader does:
        // a stored whole document resolves only where the probe can read it (see
        // `a_hover_first_page_is_not_the_whole_document_a_pin_opens`).
        crate::readers::pdf_preview::initialize_apartment();

        // The setting and the engine choice, put where this test asks and put back when it
        // is done: the setting because the pin's mode must not be read from it, the choice
        // because `office_formats::page_engine` answers from the latched one (see
        // `libre_formats`'s own seeding of the same pair).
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

        // A ranged document of the render engine's own list: owed exactly when the pin
        // stands whole, at the setting either way.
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

        // The Office families, under every engine the choice can name: owed where the
        // engine in effect ranges its hover, and for Microsoft Office's whole-document export,
        // at the setting off — the forced-whole pin this is for — and never where the pin
        // stands as the page.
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

                // What the pin resolves to once a whole PDF is in the cache, per kind.
                match in_effect {
                    Some(OfficeEngine::MicrosoftOffice) => {
                        // A page another engine drew is never opened as this engine's work,
                        // however the pin stands.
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
                        // No page selection to ask for: the one conversion is whole already
                        // and is kept under the engine's own name, owed nothing.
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

        // The kinds that are whole already owe nothing in either mode: a page resolves to
        // itself, and a book nothing has converted yet resolves to nothing.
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

    /// It is revealed exactly once, and only by a document that arrived **at a box its pin published
    /// after the viewer was created**: the box it was created with is the band that stood before the
    /// pin was taken up on this file, and a window put up there is a second window beside the pin.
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

    /// A reveal that lands while its pin is behind the listing must put the pin in front
    /// before it asks for the caret: the ask is made on an inactive host and takes
    /// nothing, and a pin left behind the listing is a document nobody can see. The late
    /// reveal is the ordinary one for a document still owed its whole conversion at the
    /// take-up — a deck converted whole arrives long after the press that pinned it put
    /// this process in front, where a cached whole document reveals under that press.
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

    /// A pin whose window goes off the screen is suspended rather than closed, and a pin that comes
    /// back is resumed: the document is kept, which is the whole of what a pin is for.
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

    /// Nothing is suspended before it is up, and a viewer is closed exactly once however many roads
    /// reach the close.
    #[test]
    fn nothing_is_suspended_before_it_is_up_and_a_close_is_owed_once() {
        let mut life = Life::Arriving;
        assert_eq!(life.settle(false), Step::Nothing);

        let mut life = Life::Suspended;
        assert_eq!(life.closed(), Step::Close);
        assert_eq!(life.closed(), Step::Nothing);
        assert!(life.is_closed());
    }

    /// A viewer is up for the pin that owns it and for no other: two pins are two documents, and a
    /// pin whose window went off the screen is still that pin's viewer, suspended rather than gone.
    #[test]
    fn a_viewer_is_up_for_the_pin_that_owns_it_and_for_no_other() {
        let _room = the_viewers_room();
        let (first, second) = (9_100_001, 9_100_002);

        publish_the_live_owners(vec![first, second]);
        assert!(is_up_for(first));
        assert!(is_up_for(second));
        assert!(!is_up_for(9_100_003), "a pin with no viewer of its own");

        // The second pin put away: its viewer is suspended, so it is still on the screen for its
        // own pin and says nothing about the first's.
        publish_the_live_owners(vec![first]);
        assert!(is_up_for(first));
        assert!(
            !is_up_for(second),
            "a viewer let go of is not up for its pin"
        );

        // And the last one closed: nothing is up at all, which is what the paint's fast path reads.
        publish_the_live_owners(Vec::new());
        assert!(!is_up_for(first));
        assert!(!ANY_VIEWER_UP.load(Ordering::Acquire));
    }

    /// **A band whose middle is Chromium's owes a paint the moment that answer changes, and not one
    /// before it.**
    ///
    /// What the pin fills the band with is the document's frame on every road (`paint::the_document_holds_the_band`
    /// in the preview's own paint), so the pass a document is revealed in is the pass the pin is owed a
    /// paint by — the middle of that frame has just come to hold a page. A pass that published the same
    /// list it published before changed nothing of what the band holds, and asks for none: a paint a tick
    /// for a document standing still is a frame nobody asked for (see `the_band_owes_a_repaint`).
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

    /// **A box is published into a cell rather than queued, and a hand that has moved a hundred times
    /// has left one.**
    ///
    /// It is what keeps a viewer from tailing the window it stands in: the pin publishes a box per
    /// pointer move and every one of them is replaced by the one after it, so what a take-up carries
    /// out is where the hand has got to rather than where it has been (see `PLACED_BOXES`).
    #[test]
    fn a_drag_leaves_the_box_the_hand_is_at_now_rather_than_a_backlog() {
        let (first, second) = (9_100_005, 9_100_006);
        let area = |x: i32| Area {
            x,
            y: 40,
            width: 640,
            height: 480,
        };

        // A thread only just begun owes no box of a run before it (see `viewer_thread`).
        PLACE_ASKED.store(false, Ordering::Release);
        if let Ok(mut boxes) = PLACED_BOXES.lock() {
            boxes.clear();
        }

        // A hand carrying one pin: three boxes published, and the cell holds the last.
        publish_a_box(first, area(10));
        publish_a_box(first, area(20));
        publish_a_box(first, area(30));

        // And a second pin's box is a cell of its own — one pin's move is no box of another.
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

    /// **A fact that decides whether a pin holds a document at all is answered as a placement**, so the
    /// four states a pair can be in are read here: a band owed a document with none, a document on its
    /// way, one that stands at the band, one that stands somewhere else, and a band that is not a
    /// document's any more with a viewer still in it.
    ///
    /// It is the whole of what the preview loop's tick asks (`place_pinned_siblings`,
    /// `the_pins_document_is_not_where_it_belongs`), and the pin's own mode both ways arrives at it as
    /// an answer rather than as a road of its own.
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
        // An ask is one viewer owed a pin, which is what a band with no viewer up is answered by.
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

        // And a document that is on its way is the answer to that ask rather than a reason to ask a
        // second time — the arriving list is the viewer thread's own word for it.
        an_ask(true);
        publish_the_arriving_owners(vec![pin]);
        assert!(
            !a_placement_is_owed(pin, area(10), true),
            "a document already on its way is not asked for twice"
        );

        // A document standing at its band is owed nothing at all, and one standing somewhere else is
        // owed the move (see `a_move_is_owed`).
        an_ask(true);
        publish_the_arriving_owners(Vec::new());
        publish_the_live_owners(vec![pin]);
        publish_the_standing_boxes(vec![(pin, area(10))]);
        assert!(!a_placement_is_owed(pin, area(10), true));
        assert!(
            a_placement_is_owed(pin, area(200), true),
            "a document that stands somewhere else is one to move"
        );

        // **The row off is the same question answered the other way.** A viewer standing in a band that
        // is no longer a document's is a document to let go of, and so is one still on its way; a band
        // that holds no document and owes none asks nothing.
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

    /// **A box a viewer already stands at is owed nothing, and a box it does not is owed a move.**
    ///
    /// The whole of why maximizing and centring a pinned document were a frame behind the pin: a road
    /// that places twice — the pin's own commit at the new box, then the band's — asked for two round
    /// trips to another thread and two `SetWindowPos` calls for one rectangle. The box a viewer stands
    /// at is the one a pass took it up at, so the second ask is answered without a pass at all (see
    /// `a_viewer_stands_at`).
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

        // **A viewer that is not on the screen stands nowhere.** It is suspended with its window
        // hidden, so a pin brought back up is owed a placement of the box it comes back at — which is
        // the filter `the_boxes_the_viewers_stand_at` puts on what a pass publishes, read here the way
        // that function reads a pass's hosts.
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

    /// An ask is one viewer per file per pin: the same document pinned twice is two viewers, a
    /// second ask in the same pin is nothing, and one pin closing takes its own ask and no other.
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

    /// Closing by a document's own name lets go of the viewer opened on its converted PDF:
    /// an ask is keyed on the resolved file (`open`), so a close asked for by the source
    /// name — the take-down a swap makes when the incoming file is a film or a picture —
    /// resolves the same way, or it lets go of nothing and leaves the viewer standing
    /// over the file that replaced the document. Where the artifact is gone, the owner's
    /// asks go whole.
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

        // The ask stands under the resolved name, as `open` left it.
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

        // And where the artifact is no longer there to resolve to, the owner's ask goes
        // whole rather than standing.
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

    /// Nothing is opened where there is no resolved file: a document whose whole conversion
    /// has not landed — a cold pin anticipated as a document before its page exists whole —
    /// answers no and leaves no ask behind, rather than handing Chromium the document
    /// itself to open. The placement road asks again once the whole document lands.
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

    /// **Two PDFs walked in one pin leave one viewer, standing in the inset band.**
    ///
    /// The ask that steps onto the second file names the band that stood when it was made, and the pin
    /// is taken up at the box of the document it shows now *after* that: a viewer revealed at the box it
    /// was created with is a window of its own beside the pin until a box change snaps it in. So the box
    /// a document arrives at is the last one its pin published, and exactly one viewer is left (see
    /// `Life::navigated`, `Seat::place` and `Seat::replaced_by`).
    ///
    /// And **the file a walk left is not taken down: it is stepped onto**, which is the whole of what
    /// keeps the band from being emptied between the two documents — the same browser navigated, with the
    /// page it was showing standing until the next one commits (see `Seat::a_walk_keeps_it` and
    /// `Host::navigates_to`).
    #[test]
    fn a_walk_of_two_pdfs_leaves_one_viewer_in_the_band() {
        let pin = 9_100_011;
        // The band of the page the pin was showing, and the band of the page it shows now: the second
        // is what the pin publishes once it is taken up on the file the walk stepped onto.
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

        // What the thread's `Command::Open` answers, in that order: what the standing viewer is stepped
        // onto, or — where it is not one the walk keeps — the pin's other document let go of and this
        // one created at the box the ask named.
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

        // What the pass answers once the document has arrived and the box has come with it.
        fn arrive(seat: &mut Seat) -> Step {
            seat.arrived = true;
            seat.life.navigated(seat.arrived, seat.placement.placed())
        }

        let mut seats = Vec::new();

        // **A document that arrived before its pin's box did is not shown**: the box it was created with
        // is the band of the file before it.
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

        // **And the walk is a navigation of that same viewer**, which is the whole of why the band is
        // never emptied between the two documents: the seat is kept, it is arriving again, and the page
        // it was showing stands until the next one arrives.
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

        // **A step onto a file that is not a page of Chromium's is not one it keeps.** The viewer is
        // taken down and another document asked for, which is the road a walk off a document onto a
        // picture has always been.
        let mut seats = vec![Seat::create(Path::new("b.pdf"), pin, the_inset_band, true)];
        seats[0].life = Life::Shown;
        assert!(!open(&mut seats, "c.png", pin, the_band_before));
        assert_eq!(
            seats.len(),
            1,
            "the file the walk left is gone before this one is made"
        );
        assert_eq!(seats[0].path, Path::new("c.png"));

        // Another pin's document is another document, and no file of this pin's takes it down.
        let other = Seat::create(Path::new("b.pdf"), 9_100_012, the_inset_band, true);
        assert!(!other.replaced_by(Path::new("c.pdf"), pin));
        assert!(!other.replaced_by(Path::new("b.pdf"), other.owner));
        assert!(other.replaced_by(Path::new("c.pdf"), other.owner));
    }

    /// **Our chrome claims input only on its own strips.** A viewer's window — or Chromium's own child
    /// of it, its find box and its page included — is the document's, and the app claims nothing it is
    /// sent there; a window of the pin's own, and a desktop with no viewer on it, are what they always
    /// were (see `a_documents_window`).
    #[test]
    fn a_viewer_window_and_its_chromium_child_are_the_documents() {
        use windows::Win32::UI::WindowsAndMessaging::{CreateWindowExW, WS_POPUP};
        let _room = the_viewers_room();
        register_class();

        unsafe {
            // A viewer, a child of it of another class — what Chromium's own furniture is, at whatever
            // class a browser spells it — and a window of the pin's own.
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

            // A desktop with no viewer up claims nothing, whatever the window is.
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

    /// The notch a viewer is handed is the message Windows would have made: the delta in the high
    /// word of `wParam`, and the point in screen coordinates in `lParam`.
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

    /// **Once shutdown has begun a late open starts no thread and records no ask.** The latch
    /// is set before the engine lock is taken, so an open that raced it sees it and refuses.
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

    /// A resume release clears the asks and leaves the engine able to begin again: it must not
    /// latch the run shut the way `shutdown` does.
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
