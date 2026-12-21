use crate::app::engine_processes;
use crate::config::config::{engine_give_up, OfficeEngine, PreviewType};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::formats::office_formats::{app_for, container_kind, OfficeApp};
use crate::shell::cloud_files;
use crate::ui::preview_window;
use once_cell::sync::Lazy;
use std::collections::VecDeque;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicU32, AtomicU64, Ordering};
use std::sync::{Arc, Condvar, Mutex};
use std::time::{Duration, Instant, SystemTime};

use windows::Win32::Foundation::{LPARAM, WPARAM};
use windows::Win32::System::Com::{CoInitializeEx, COINIT_APARTMENTTHREADED};
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, MsgWaitForMultipleObjectsEx, PeekMessageW, PostThreadMessageW,
    TranslateMessage, MSG, MWMO_INPUTAVAILABLE, PM_REMOVE, QS_ALLINPUT, WM_APP,
};

use super::engines::{end_owned_office, wait_for_exit, Engine, Engines};
use super::renderers::{render_target, slide_export_width, take_render, PreparedSource};

/// The message a request is announced with on the worker's own thread queue.
const WM_OFFICE_RENDER: u32 = WM_APP + 3;

/// How long a file that refused a page is left alone. Office refused it for a
/// reason — a password, a repair dialog, a document in Protected View — and the
/// answer will not be different a moment later, so the wait is the user's. It is
/// short enough that a refusal that was really the machine's — an Office that would
/// not start, a license that had to be sorted out — is tried again before long.
const FAILURE_BACKOFF: Duration = Duration::from_secs(120);
/// How long a queued request is still worth running. A render can take seconds,
/// and by the time a long one is done the pointer has moved on.
const REQUEST_STALE_SECS: u64 = 30;

/// How long the worker may be inside one piece of work before it is given up on.
/// Files remembered as having refused a page. The map is cleared wholesale when it
/// is full, the way the app's other memories are: what a refusal costs is a wait,
/// so a few of them are worth remembering and a list of them is not.
const FAILURE_CACHE_MAX_ENTRIES: usize = 64;

pub(super) struct RenderRequest {
    pub(super) source: PathBuf,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) generation: u64,
    pub(super) requested: Instant,
}

/// What failed, the version of the file that failed, and when. Held in memory
/// only: a failure is not a property of the file worth keeping across runs. What
/// Office said about it is kept beside this, in the diagnostic below.
struct Failure {
    modified: Option<SystemTime>,
    len: u64,
    at: Instant,
}

static REQUEST: Lazy<Mutex<Option<RenderRequest>>> = Lazy::new(|| Mutex::new(None));
/// Whole-document conversions asked for by pins, kept apart from the hover's page
/// slot: a hover request is newest-wins and short-lived, while a pin waiting on its
/// whole document has asked for that file by name and must not have its request
/// replaced by another hover. Entries are deduplicated; the worker takes the oldest.
static WHOLE_REQUESTS: Lazy<Mutex<VecDeque<PathBuf>>> = Lazy::new(|| Mutex::new(VecDeque::new()));
/// The whole document this worker is exporting now, with the generation that took it.
/// What abandonment and switching the tier off read to end a pin's wait with a refusal
/// rather than leaving it polling for a conversion no worker will finish.
static WHOLE_ACTIVE: Lazy<Mutex<Option<(u64, PathBuf)>>> = Lazy::new(|| Mutex::new(None));
static FAILURES: Lazy<Mutex<crate::cache::BoundedCache<PathBuf, Failure>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(FAILURE_CACHE_MAX_ENTRIES)));
static WORKER_HANDLE: Lazy<Mutex<Option<WorkerHandle>>> = Lazy::new(|| Mutex::new(None));
static WORKER_STARTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));
/// Which worker is the current one.
///
/// A worker that has been given up on keeps running — nothing can stop a COM call
/// — and this is what keeps it from being mistaken for the worker that replaced
/// it, including when it finally returns and cleans up.
pub(super) static WORKER_GENERATION: AtomicU64 = AtomicU64::new(0);
static WORKER_THREAD: AtomicU32 = AtomicU32::new(0);

/// How long shutdown waits for a worker that is finishing on its own before ending its
/// Office processes and leaving the stuck thread behind.
const SHUTDOWN_GRACE: Duration = Duration::from_secs(4);

/// The latch that says this process is shutting down: once set, no late hover or pin
/// tick may begin an engine worker or queue a request for one.
struct ShutdownLatch {
    flag: AtomicBool,
}

impl ShutdownLatch {
    const fn new() -> Self {
        Self {
            flag: AtomicBool::new(false),
        }
    }

    fn begin_shutdown(&self) -> bool {
        !self.flag.swap(true, Ordering::AcqRel)
    }

    fn is_shutting_down(&self) -> bool {
        self.flag.load(Ordering::Acquire)
    }

    fn allows_start(&self, thread_present: bool) -> bool {
        !self.is_shutting_down() && !thread_present
    }
}

static SHUTDOWN_LATCH: ShutdownLatch = ShutdownLatch::new();

fn shutting_down() -> bool {
    SHUTDOWN_LATCH.is_shutting_down()
}

/// What the proactive watchdog should do next.
#[derive(Debug, PartialEq, Eq)]
enum WatchdogStep {
    /// Nothing is busy: wait on the condvar with no timeout, zero polling.
    Idle,
    /// Wait at most this long before checking the elapsed time again.
    Wait(Duration),
    /// This generation has exceeded the give-up bound: abandon it.
    Abandon(u64),
}

fn watchdog_step(busy: Option<(u64, Instant)>, now: Instant, give_up: Duration) -> WatchdogStep {
    let Some((generation, since)) = busy else {
        return WatchdogStep::Idle;
    };
    let elapsed = now.saturating_duration_since(since);
    if elapsed >= give_up {
        WatchdogStep::Abandon(generation)
    } else {
        WatchdogStep::Wait(give_up - elapsed)
    }
}

/// The work a worker is inside, and which generation of worker is inside it. Every
/// step that can block is done inside this marker — the render, and the engine
/// being ended — so "the worker is stuck" is a question about the whole thread
/// rather than about one call in it. The condvar is what the proactive watchdog waits
/// on, so nothing polls while no work is in flight.
struct WorkTracker {
    busy: Mutex<Option<(u64, Instant)>>,
    changed: Condvar,
}

impl WorkTracker {
    const fn new() -> Self {
        Self {
            busy: Mutex::new(None),
            changed: Condvar::new(),
        }
    }

    fn lock(&self) -> std::sync::MutexGuard<'_, Option<(u64, Instant)>> {
        self.busy
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    fn notify_all(&self) {
        self.changed.notify_all();
    }

    fn wait<'a>(
        &self,
        guard: std::sync::MutexGuard<'a, Option<(u64, Instant)>>,
    ) -> std::sync::MutexGuard<'a, Option<(u64, Instant)>> {
        self.changed
            .wait(guard)
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    fn wait_timeout<'a>(
        &self,
        guard: std::sync::MutexGuard<'a, Option<(u64, Instant)>>,
        timeout: Duration,
    ) -> std::sync::MutexGuard<'a, Option<(u64, Instant)>> {
        self.changed
            .wait_timeout(guard, timeout)
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .0
    }

    /// Mark `generation` busy, if it is still current and no newer worker already owns
    /// the marker. `true` when the marker changed.
    fn begin(&self, generation: u64, is_current: bool) -> bool {
        if !is_current {
            return false;
        }
        let mut busy = self.lock();
        if !is_current {
            return false;
        }
        if busy.is_some_and(|(busy_generation, _)| busy_generation != generation) {
            return false;
        }
        *busy = Some((generation, Instant::now()));
        self.changed.notify_all();
        true
    }

    /// Clear the marker, only when it belongs to `generation`: a stale worker cannot
    /// clear the busy marker of the worker that replaced it.
    fn end(&self, generation: u64) -> bool {
        let mut busy = self.lock();
        if busy
            .as_ref()
            .is_some_and(|(busy_generation, _)| *busy_generation == generation)
        {
            *busy = None;
            self.changed.notify_all();
            true
        } else {
            false
        }
    }

    fn busy(&self) -> Option<(u64, Instant)> {
        *self.lock()
    }

    fn busy_generation(&self) -> Option<u64> {
        self.busy().map(|(generation, _)| generation)
    }

    fn is_stuck(&self, give_up: Duration) -> bool {
        self.busy()
            .is_some_and(|(_, since)| since.elapsed() >= give_up)
    }
}

static WORK_TRACKER: WorkTracker = WorkTracker::new();
static WATCHDOG: Lazy<Mutex<Option<std::thread::JoinHandle<()>>>> = Lazy::new(|| Mutex::new(None));

struct WorkerHandle {
    handle: std::thread::JoinHandle<()>,
    done: Arc<(Mutex<bool>, Condvar)>,
}

impl WorkerHandle {
    fn wait_finished(&self, timeout: Duration) -> bool {
        let (lock, condvar) = &*self.done;
        let done = lock.lock().unwrap_or_else(|poisoned| poisoned.into_inner());
        if *done {
            return true;
        }
        let (done, _) = condvar
            .wait_timeout(done, timeout)
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        *done
    }
}

struct WorkerFinishSignal(Arc<(Mutex<bool>, Condvar)>);

impl Drop for WorkerFinishSignal {
    fn drop(&mut self) {
        let (lock, condvar) = &*self.0;
        *lock.lock().unwrap_or_else(|poisoned| poisoned.into_inner()) = true;
        condvar.notify_all();
    }
}

/// Whether the render tier may run at all: the `Document` gate in the tray's
/// `Preview Types` submenu.
///
/// A cache budget of nothing is not a switch. An Office document has no other
/// source for its preview, so a page still has to be rendered to be shown — it is
/// simply not kept once the hover that asked for it is over.
pub(crate) fn enabled() -> bool {
    PreviewType::Document.enabled()
}

/// The page held for this document, if one has been drawn for it.
///
/// What the page *is* is not asked here: whether a page can actually be read out of the file it
/// is kept as is a question for the side that draws it (`office_preview`), whose threads may
/// talk to the PDF engine — this one is apartment-threaded for Office, and a WinRT call waited
/// on from here would deadlock.
pub(crate) fn held_page(source: &Path) -> Option<Page> {
    document_cache::page(source, OfficeEngine::MicrosoftOffice.as_str())
}

/// The cache name a whole document exported by this tier is kept under: the same
/// `-full` name the ranged engines use, side by side with the hover's first page
/// (see `document_cache::whole_engine`).
fn whole_key() -> String {
    document_cache::whole_engine(OfficeEngine::MicrosoftOffice.as_str())
}

/// Whether this tier exports a whole document for `source` as well as a first page.
///
/// Every family Office draws has a whole-document export: Word and PowerPoint write
/// all pages or slides, and Excel lays every printable sheet out into one workbook
/// PDF (through its print pipeline, so a machine with no printer refuses it and the
/// pin keeps the first page).
pub(crate) fn whole_supported(source: &Path) -> bool {
    app_for(source).is_some()
}

/// The whole document held for this document, if one has been exported: the PDF a
/// pin hands to Chromium in Full Mode (see `pdf_viewer::viewer_pdf_for`).
pub(crate) fn held_whole_page(source: &Path) -> Option<Page> {
    document_cache::page(source, &whole_key())
}

/// Whether this tier has turned down the whole document for this version of `source`:
/// a pin waiting on that conversion reads it as the conversion not coming and keeps
/// the hover's first page it already has.
pub(crate) fn whole_refused(source: &Path) -> bool {
    document_cache::refused(source, &whole_key())
}

/// Mark a whole conversion refused when no whole page has landed for it: ending a
/// pin's wait is what the mark is for, and a page that did land is never marked over.
fn refuse_whole_if_missing(source: &Path) {
    if held_whole_page(source).is_none() {
        document_cache::refuse(source, &whole_key());
    }
}

/// Whether the page held for this document is narrower than one rendered for a box `width` wide
/// would be.
///
/// It is a question about a raster a family exported *for the box*: a slide is exported at the
/// width it is asked for, so a deck that was first previewed on a smaller display holds a page
/// that a larger one would draw softer than it could — worth replacing, which is what this
/// answers — and one already exported at the cap is not, which is what keeps asking for it from
/// being a loop. The one other raster Office draws for this app is the picture a workbook is
/// answered with where no page can be exported, and it is not exported for the box at all: it is
/// the used range at the range's own size, bounded by the picture's own limits, so a second
/// render of it would write the same picture again — asking for one would be a render paid on
/// every hover (see `page_is_workbook_picture`). Every other family's page is a PDF the size its
/// document makes it, whatever box the render was asked for. What the held page's own width is,
/// is read from the page itself (see `document_cache::size`).
pub(crate) fn page_is_narrower_than(source: &Path, page: &Page, width: u32) -> bool {
    page.kind == PageKind::Png
        && !page_is_workbook_picture(source, page)
        && document_cache::size(source, OfficeEngine::MicrosoftOffice.as_str())
            .is_some_and(|(export_width, _)| export_width < slide_export_width(width))
}

/// Whether the page held for this document is the picture a workbook is answered with where no
/// page can be exported, rather than a page drawn for the document.
///
/// It is the one thing about a page that the kind it is kept under no longer says: a workbook's
/// picture is a PNG now, exactly as a slide's export is (see `copy_used_range_picture`), and the
/// two are told apart by the family the document belongs to — which is the file's own answer,
/// read here the same way the render tier reads it before it draws anything. What the question is
/// asked for: a picture is only as good as the pixels it holds, so it is placed as a bitmap
/// rather than enlarged to the display (`office_preview::SourceKind`), and a display larger than
/// it is not a reason to render it again. A `.bmp` answers as a picture whatever family it is
/// kept for, since that is the only thing that ever wrote one.
pub(crate) fn page_is_workbook_picture(source: &Path, page: &Page) -> bool {
    matches!(page.kind, PageKind::Png | PageKind::Bmp)
        && (page.kind == PageKind::Bmp || app_for(source) == Some(OfficeApp::Excel))
}

/// The hover a page was drawn for is over: it is no longer being waited on, so at a budget of
/// nothing it is given up now rather than lingering until the next render happens to make room.
pub(crate) fn hover_ended(source: &Path) {
    document_cache::hover_ended(source);
}

/// Ask for a page to be rendered, unless one is already waiting or the file has
/// just refused to give one.
pub(crate) fn request(source: &Path, width: u32, height: u32, generation: u64) {
    if !enabled() || shutting_down() {
        return;
    }

    if failed_recently(source) {
        // Nothing to wait for: the preview is told at once so the spinner it may
        // be showing comes down rather than timing out.
        preview_window::notify_office_render(source, generation, false);
        return;
    }

    // A worker that has been inside one piece of work for longer than any of them
    // takes is not coming back — a dialog inside Office holds a COM call for good
    // — so it is left where it is, the Office process it started is ended with it,
    // and the request goes to a worker that can answer it. This is what keeps one
    // stuck document, or one stuck quit, from costing every document after it.
    if work_is_stuck() {
        abandon_worker();
    }

    if let Ok(mut slot) = REQUEST.lock() {
        *slot = Some(RenderRequest {
            source: source.to_path_buf(),
            width,
            height,
            generation,
            requested: Instant::now(),
        });
    }

    let thread = WORKER_THREAD.load(Ordering::Acquire);
    if thread != 0 {
        unsafe {
            let _ = PostThreadMessageW(thread, WM_OFFICE_RENDER, WPARAM(0), LPARAM(0));
        }
        return;
    }

    start_worker();
}

/// Ask for the whole document for `source`, for a pin that will open it in the PDF
/// viewer: the original file is exported whole, kept under the `-full` name, and never
/// condensed (see `office_render::render_whole_request`).
///
/// Separate from `request`, which serves a hover's first page: a pin's whole
/// conversion must not be replaced by a later hover's page request, and a hover's
/// cached page is not the whole document. Nothing is waited on here; the caller polls
/// `pdf_viewer::whole_pdf_is_owed` until the conversion lands or is refused.
pub(crate) fn request_whole(source: &Path) {
    if !enabled() || shutting_down() || !whole_supported(source) {
        return;
    }
    if held_whole_page(source).is_some() || whole_refused(source) {
        return;
    }

    if work_is_stuck() {
        abandon_worker();
    }

    if WHOLE_ACTIVE.lock().ok().is_some_and(|active| {
        active
            .as_ref()
            .is_some_and(|(_, active_source)| active_source == source)
    }) {
        return;
    }

    let Ok(mut requests) = WHOLE_REQUESTS.lock() else {
        return;
    };
    if requests.iter().any(|queued| queued == source) {
        return;
    }
    requests.push_back(source.to_path_buf());

    let thread = WORKER_THREAD.load(Ordering::Acquire);
    if thread != 0 {
        unsafe {
            let _ = PostThreadMessageW(thread, WM_OFFICE_RENDER, WPARAM(0), LPARAM(0));
        }
        return;
    }

    start_worker();
}

/// Take the next whole-document request and record it as this generation's active
/// work, so abandonment can end the right pin's wait.
fn take_whole_request(generation: u64) -> Option<PathBuf> {
    if !is_current_worker(generation) {
        return None;
    }
    let source = WHOLE_REQUESTS.lock().ok()?.pop_front()?;
    if !is_current_worker(generation) {
        if let Ok(mut requests) = WHOLE_REQUESTS.lock() {
            requests.push_front(source);
        }
        return None;
    }
    if let Ok(mut active) = WHOLE_ACTIVE.lock() {
        *active = Some((generation, source.clone()));
    }
    Some(source)
}

/// Clear the active whole document if it is still this generation's.
fn finish_whole(generation: u64, source: &Path) {
    if let Ok(mut active) = WHOLE_ACTIVE.lock() {
        if active
            .as_ref()
            .is_some_and(|(active_generation, active_source)| {
                *active_generation == generation && active_source == source
            })
        {
            *active = None;
        }
    }
}

fn has_whole_requests() -> bool {
    WHOLE_REQUESTS
        .lock()
        .ok()
        .is_some_and(|requests| !requests.is_empty())
}

/// End the pin wait for the whole document the worker is inside: called when the
/// worker is given up on or the tier is switched off, where the COM call cannot be
/// cancelled and no completion will reach a live worker.
fn refuse_the_whole_in_flight() {
    let source = WHOLE_ACTIVE
        .lock()
        .ok()
        .and_then(|mut active| active.take().map(|(_, source)| source));
    if let Some(source) = source {
        refuse_whole_if_missing(&source);
    }
}

/// End every queued whole conversion's pin wait and drop the queue: a tier being
/// switched off will not run them.
fn refuse_queued_whole_requests() {
    let queued: Vec<PathBuf> = match WHOLE_REQUESTS.lock() {
        Ok(mut requests) => requests.drain(..).collect(),
        Err(_) => return,
    };
    for source in queued {
        refuse_whole_if_missing(&source);
    }
}

/// Remember that this version of the file produced no page, so the next hover
/// does not ask again.
pub(crate) fn remember_failure(source: &Path) {
    let metadata = std::fs::metadata(source).ok();
    let failure = Failure {
        modified: metadata
            .as_ref()
            .and_then(|metadata| metadata.modified().ok()),
        len: metadata.map(|metadata| metadata.len()).unwrap_or(0),
        at: Instant::now(),
    };

    if let Ok(mut failures) = FAILURES.lock() {
        failures.insert(source.to_path_buf(), failure);
    }
}

/// Stop the worker, waiting for it for a bounded grace period and joining it only when
/// it has finished on its own: a COM call into Office cannot be cancelled, and waiting
/// on one would hold the app's exit for as long as Office takes.
///
/// The shutting-down latch is set first, so no late request can spawn a worker once
/// this begins. When the grace period runs out, what the worker started is ended here
/// and the stuck thread is detached: it goes with the process. Those are this app's own
/// Office processes and nobody else's: an instance the user is working in is not one
/// this app created, and is never one of these.
pub(crate) fn shutdown() {
    SHUTDOWN_LATCH.begin_shutdown();
    WORK_TRACKER.notify_all();
    wake();

    if let Some(watchdog) = WATCHDOG
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
        .take()
    {
        let _ = watchdog.join();
    }

    let worker = WORKER_HANDLE
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
        .take();

    if work_in_flight() {
        end_owned_office();
    }

    let Some(worker) = worker else {
        end_owned_office();
        crate::app::engine_processes::remove_own_state_file();
        return;
    };

    if worker.wait_finished(SHUTDOWN_GRACE) {
        let _ = worker.handle.join();
        crate::app::engine_processes::remove_own_state_file();
        return;
    }

    // The worker is still inside a call that cannot be cut short — a modal Word dialog
    // during Quit, say. End what it started, mark its generation stale and detach it.
    end_owned_office();
    WORKER_GENERATION.fetch_add(1, Ordering::AcqRel);
    let thread = WORKER_THREAD.load(Ordering::Acquire);
    let _ = WORKER_THREAD.compare_exchange(thread, 0, Ordering::AcqRel, Ordering::Acquire);
    drop(worker.handle);
    crate::app::engine_processes::remove_own_state_file();
}

/// Let go of every engine at once, for a preview kind that has been switched off.
///
/// The processes are ended from here rather than waited for on the worker: what the
/// worker is asked for is the tidy half — its slots cleared, the COM objects released
/// on the apartment that made them — and a worker that is inside a call it cannot cut
/// short would hold a process nothing can be previewed from for good. So it is told
/// to look at the gate now, and the processes go whether it looks or not.
///
/// Called from the preview loop, which is where the tray's ask for it arrives: the
/// processes are this process's children, so a tray that ended them would end nothing.
/// Every call here is a request and none waits.
pub(crate) fn stop_engines() {
    refuse_the_whole_in_flight();
    refuse_queued_whole_requests();
    end_owned_office();
    wake();
}

/// Wake the worker so it looks at its slots and its kept engines' clocks again: what a new
/// request, a changed setting, a local preview going and a shutdown all ask for.
///
/// Nothing is put down for it — what changed is read by the worker itself when it looks —
/// and a worker that is not running has nothing to wake.
pub(crate) fn wake() {
    let thread = WORKER_THREAD.load(Ordering::Acquire);
    if thread != 0 {
        unsafe {
            let _ = PostThreadMessageW(thread, WM_OFFICE_RENDER, WPARAM(0), LPARAM(0));
        }
    }
}

fn work_in_flight() -> bool {
    WORK_TRACKER.busy().is_some()
}

/// Whether the worker has been inside one piece of work for longer than the give-up
/// bound (`engine_give_up_seconds` in `config.ini`, 60 s by default): the work that can
/// block is not only the render — quitting an engine is another COM call, and a dialog
/// inside Office holds any of them for as long as it is up.
fn work_is_stuck() -> bool {
    WORK_TRACKER.is_stuck(engine_give_up())
}

/// Stop counting on the worker that is inside a piece of work, and end the Office
/// process it started.
///
/// The thread itself is left where it is: it is inside a COM call nothing can
/// cancel, and what it holds is one document's render, which is not worth the
/// tier. Its generation is moved on so that everything it does on the way out —
/// clearing the thread id, ending an engine — is conditional on it still being the
/// current worker, which it no longer is.
fn abandon_worker() {
    if let Some(generation) = WORK_TRACKER.busy_generation() {
        abandon_generation(generation, true);
    }
}

/// Abandon `generation`, once — only if it is still the current worker and, when
/// `only_if_stuck` is set, still past the give-up bound. `true` when it was claimed.
fn abandon_generation(generation: u64, only_if_stuck: bool) -> bool {
    {
        let mut busy = WORK_TRACKER.lock();
        let Some((busy_generation, since)) = *busy else {
            return false;
        };
        if busy_generation != generation {
            return false;
        }
        if only_if_stuck && since.elapsed() < engine_give_up() {
            return false;
        }
        if !is_current_worker(generation) {
            *busy = None;
            WORK_TRACKER.notify_all();
            return false;
        }
        let old_tid = WORKER_THREAD.load(Ordering::Acquire);
        if WORKER_GENERATION
            .compare_exchange(
                generation,
                generation + 1,
                Ordering::AcqRel,
                Ordering::Acquire,
            )
            .is_err()
        {
            return false;
        }
        let _ = WORKER_THREAD.compare_exchange(old_tid, 0, Ordering::AcqRel, Ordering::Acquire);
        *busy = None;
        WORK_TRACKER.notify_all();
    }

    refuse_the_whole_in_flight();
    end_owned_office();
    true
}

fn ensure_watchdog() {
    if shutting_down() {
        return;
    }
    let mut slot = WATCHDOG
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    if slot.as_ref().is_some_and(|handle| !handle.is_finished()) {
        return;
    }
    *slot = Some(std::thread::spawn(watchdog_main));
}

/// The proactive stuck-worker watchdog: waits on the work tracker's condvar with zero
/// polling while nothing is busy, and with one timed wait to the give-up deadline while
/// a worker is inside work. It exits as soon as shutdown raises the latch.
fn watchdog_main() {
    loop {
        let mut busy = WORK_TRACKER.lock();
        if shutting_down() {
            return;
        }
        match watchdog_step(*busy, Instant::now(), engine_give_up()) {
            WatchdogStep::Idle => {
                busy = WORK_TRACKER.wait(busy);
            }
            WatchdogStep::Wait(remaining) => {
                busy = WORK_TRACKER.wait_timeout(busy, remaining);
            }
            WatchdogStep::Abandon(generation) => {
                drop(busy);
                abandon_generation(generation, true);
            }
        }
    }
}

fn failed_recently(source: &Path) -> bool {
    let metadata = std::fs::metadata(source).ok();
    let modified = metadata
        .as_ref()
        .and_then(|metadata| metadata.modified().ok());
    let len = metadata.map(|metadata| metadata.len()).unwrap_or(0);

    let Ok(mut failures) = FAILURES.lock() else {
        return false;
    };
    let Some(failure) = failures.get(source) else {
        return false;
    };

    failure.modified == modified && failure.len == len && failure.at.elapsed() < FAILURE_BACKOFF
}

// --------------------------------------------------------------- the worker

/// What one request came to.
///
/// The difference between the last two matters: a document that refused a page is
/// worth leaving alone for a while, while an engine that would not start is the
/// machine's problem and says nothing about the document — so only a refusal is
/// remembered against the file.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum RenderOutcome {
    /// The page is in the cache.
    Rendered,
    /// Office was asked and gave no page.
    Refused,
    /// There was no engine to ask: Office would not start, or the family has none.
    NoEngine,
}

fn start_worker() {
    if !SHUTDOWN_LATCH.allows_start(WORKER_THREAD.load(Ordering::Acquire) != 0) {
        return;
    }
    let Ok(_starting) = WORKER_STARTING.lock() else {
        return;
    };
    if !SHUTDOWN_LATCH.allows_start(WORKER_THREAD.load(Ordering::Acquire) != 0) {
        return;
    }

    let done = Arc::new((Mutex::new(false), Condvar::new()));
    let finish = WorkerFinishSignal(Arc::clone(&done));
    let handle = std::thread::spawn(move || {
        let _finish = finish;
        worker_main();
    });
    let mut slot = WORKER_HANDLE
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    *slot = Some(WorkerHandle { handle, done });
}

/// The engine thread: an apartment-threaded COM thread with a message pump.
///
/// Office automation is OLE automation, and OLE automation is apartment-bound:
/// the calls marshal back into this thread, which has to be pumping messages for
/// them to be delivered. That is why this thread is apartment-threaded and
/// pumped — the opposite of every other worker in this app, which initializes a
/// multithreaded apartment for WinRT.
fn worker_main() {
    if shutting_down() {
        return;
    }

    // Which worker this is. One that has been given up on is still running, and
    // everything it does on the way out is conditional on this still being the
    // current generation, so it cannot take the place of its replacement.
    let generation = WORKER_GENERATION.fetch_add(1, Ordering::AcqRel) + 1;

    // The thread makes itself known before anything expensive happens in it. What
    // the id is for is answering whether there is a worker to post to, and a worker
    // that is still initializing is one: publishing it after the apartment had been
    // initialized left a window — the whole of `CoInitializeEx`, which loads DLLs —
    // in which this thread existed but reported itself absent, so a request arriving
    // in it started a second worker beside this one. Two workers are not a lost
    // render either way, because the request is in the slot and whichever worker is
    // there takes it on its next wake; what they do cost is the race to store their
    // own ids, where the loser can leave a dead thread's id in the slot for every
    // request after it.
    unsafe {
        WORKER_THREAD.store(GetCurrentThreadId(), Ordering::Release);

        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
        // The thread's message queue has to exist before another thread can post
        // to it, and it only exists once something has asked for it. A post that
        // arrives before this is refused by the system and costs nothing: the
        // request it announced is already in the slot, waiting to be taken.
        let mut message = MSG::default();
        let _ = PeekMessageW(&mut message, None, 0, 0, PM_REMOVE);
    }

    // The thread id is handed back however this thread ends, a panic included:
    // losing it would leave every later request posted to a thread that is gone,
    // which is a render tier that never answers again.
    let _registration = WorkerRegistration { generation };

    let mut engines = Engines::new();

    while crate::RUNNING.load(Ordering::Acquire)
        && !shutting_down()
        && is_current_worker(generation)
    {
        pump_messages();

        if let Some(request) = take_request() {
            if request.requested.elapsed() > Duration::from_secs(REQUEST_STALE_SECS) {
                continue;
            }

            begin_work(generation);
            // A panic inside one document's render is that document's failure, not
            // the tier's: the thread goes on to the next hover.
            let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                render_request(&mut engines, &request, generation)
            }))
            .unwrap_or(RenderOutcome::Refused);
            end_work(generation);

            match outcome {
                // The page is already held: storing it is what trimmed the cache.
                RenderOutcome::Rendered => {}
                // A refusal is the document's, and is remembered against it so the
                // next hover does not ask again straight away. An engine that would
                // not start is not: that is the machine's business, and the file is
                // worth asking about again — and neither is a refusal met while the
                // tier was switched off, where it was the engines being ended under
                // the render that refused it, which would otherwise leave the file
                // unprompted for minutes over a switch.
                RenderOutcome::Refused => {
                    if is_current_worker(generation) && enabled() {
                        remember_failure(&request.source);
                    }
                }
                RenderOutcome::NoEngine => {}
            }

            if is_current_worker(generation) {
                preview_window::notify_office_render(
                    &request.source,
                    request.generation,
                    outcome == RenderOutcome::Rendered,
                );
            }
            continue;
        }

        if enabled() {
            if let Some(source) = take_whole_request(generation) {
                begin_work(generation);
                let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                    render_whole_request(&mut engines, &source, generation)
                }))
                .unwrap_or(RenderOutcome::Refused);
                end_work(generation);

                if is_current_worker(generation) {
                    if outcome != RenderOutcome::Rendered {
                        refuse_whole_if_missing(&source);
                    }
                    finish_whole(generation, &source);
                }
                continue;
            }
        }

        // Nothing to do. An engine that has gone long enough without a page is let
        // go, each on its own clock — so the family asked for most recently is the
        // one that outlives the others — and this thread ends with the last of
        // them: an app left alone should end up with no Office process and no
        // polling thread. Letting an engine go is a COM call of its own, so it
        // happens inside the marker like the rest.
        //
        // Every engine goes at once when the tier is switched off, which is what
        // clears these slots: a process ended from outside — which is what the tray
        // does, for a worker too stuck to look — leaves this side holding COM objects
        // over a process that is gone, and the hover that would have been answered
        // from one is never even asked for, since the gate is what asks.
        let switched_off = !enabled();
        if switched_off && is_current_worker(generation) {
            refuse_the_whole_in_flight();
            refuse_queued_whole_requests();
        }
        if !is_current_worker(generation) {
            break;
        }
        if engines.has_idle() || switched_off {
            begin_work(generation);
            if switched_off {
                engines.drop_all();
            } else {
                engines.drop_idle();
            }
            end_work(generation);
        }
        if engines.is_empty() {
            break;
        }

        wait_for_the_next_idle_expiry(engines.next_idle_in());
    }

    // Whatever engines are left are let go the same way, inside the marker. An
    // abandoned worker still lets its own engines drop — with abandonment semantics,
    // so their processes are ended and their COM objects released — but must not touch
    // the busy marker or anything the worker that replaced it owns.
    if !engines.is_empty() {
        if is_current_worker(generation) {
            begin_work(generation);
            engines.drop_all();
            end_work(generation);
        } else {
            engines.abandon_and_drop_all();
        }
    }

    // A request that arrived while this thread was shutting down would otherwise
    // sit in the slot with nobody to run it — and only the worker that is still
    // the current one may hand it on, since an abandoned thread starting a worker
    // would leave two of them running.
    if is_current_worker(generation) {
        WORKER_THREAD.store(0, Ordering::Release);
        let hover_waiting = REQUEST.lock().ok().is_some_and(|slot| slot.is_some());
        let whole_waiting = has_whole_requests();
        if (hover_waiting || whole_waiting)
            && crate::RUNNING.load(Ordering::Acquire)
            && !shutting_down()
        {
            start_worker();
        }
    }

    unsafe {
        windows::Win32::System::Com::CoUninitialize();
    }
}

fn is_current_worker(generation: u64) -> bool {
    WORKER_GENERATION.load(Ordering::Acquire) == generation
}

/// Hands the worker's thread id back when the thread stops being the current one,
/// whether it ends normally or unwinds out of something unexpected.
struct WorkerRegistration {
    generation: u64,
}

impl Drop for WorkerRegistration {
    fn drop(&mut self) {
        if is_current_worker(self.generation) {
            WORKER_THREAD.store(0, Ordering::Release);
        }
    }
}

fn begin_work(generation: u64) {
    if WORK_TRACKER.begin(generation, is_current_worker(generation)) {
        ensure_watchdog();
    }
}

fn end_work(generation: u64) {
    WORK_TRACKER.end(generation);
}

fn take_request() -> Option<RenderRequest> {
    REQUEST.lock().ok().and_then(|mut slot| slot.take())
}

/// Take every message off this thread's queue. There is no window to dispatch
/// to, so a message is consumed by being retrieved; what the pump is for is the
/// COM calls that Office makes back into this thread while it waits.
pub(super) fn pump_messages() {
    unsafe {
        let mut message = MSG::default();
        while PeekMessageW(&mut message, None, 0, 0, PM_REMOVE).as_bool() {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }
}

pub(super) fn wait_for_message(milliseconds: u32) {
    wait_for_message_for(Some(milliseconds));
}

/// Wait until a message arrives or until `milliseconds` have passed; `None` waits for a
/// message alone.
pub(super) fn wait_for_message_for(milliseconds: Option<u32>) {
    unsafe {
        let _ = MsgWaitForMultipleObjectsEx(
            None,
            milliseconds.unwrap_or(u32::MAX),
            QS_ALLINPUT,
            MWMO_INPUTAVAILABLE,
        );
    }
}

/// Wait until the next kept engine may be let go, or untimed when nothing is owed — a new
/// request, a changed setting, a local preview going and a shutdown all wake this thread
/// through its message queue.
fn wait_for_the_next_idle_expiry(next: Option<Duration>) {
    let wait = next.map(|left| left.as_millis().min((u32::MAX - 1) as u128) as u32);
    wait_for_message_for(wait);
}

/// Let go of an engine that failed a render, and wait out every process it recorded.
///
/// `true` when the next instance may be started — an attached user instance is the
/// user's, and an owned engine with nothing recorded is an activation whose process is
/// still starting, so starting a new one beside it would be a duplicate Office.
fn abandon_and_wait(engine: Engine) -> bool {
    let owned = !engine.attached;
    let identities: Vec<(u32, Option<u64>)> = engine
        .owned_pids
        .iter()
        .map(|pid| {
            (
                *pid,
                engine_processes::recorded_created(*pid).filter(|&created| created != 0),
            )
        })
        .collect();
    engine.abandon();

    if !owned {
        return true;
    }
    if identities.is_empty() {
        return false;
    }
    identities
        .iter()
        .all(|(pid, created)| wait_for_exit(*pid, *created))
}

pub(super) fn render_request(
    engines: &mut Engines,
    request: &RenderRequest,
    generation: u64,
) -> RenderOutcome {
    let Some(app_kind) = app_for(&request.source) else {
        return RenderOutcome::NoEngine;
    };

    // The gate every loader asks before it reads: a document whose content is
    // still in the cloud would be downloaded by the open, and the engine is not an
    // exception to that.
    if cloud_files::needs_download(&request.source) {
        return RenderOutcome::Refused;
    }

    // What the file is *called* is what got it here; what it *is* is its own
    // header's answer, and a file that is not a document at all is not worth an
    // Office start.
    if container_kind(&request.source).is_none() {
        return RenderOutcome::Refused;
    }

    // Another hover may have produced this page while this request waited.
    if held_page(&request.source).is_some() {
        return RenderOutcome::Rendered;
    }

    let Some(target) = render_target() else {
        return RenderOutcome::Refused;
    };

    // An instance that gives no page is given up on and the render is tried once
    // more on a new one, whether it was made for this request or kept warm from the
    // last: an Office that is still starting, or one whose license has run out —
    // which answers for a while and then refuses the copy with "the license to use
    // this application has expired", an answer about the instance rather than about
    // the document — refuses work for reasons that have nothing to do with the
    // file, and a fresh instance answers where the old one would not. The failed
    // instance is dropped rather than asked again, since a warm one is exactly
    // where a license runs out. Once, so that a document which will never render is
    // not asked for twice on every hover.
    // A hover's page is drawn from a condensed first-pages copy of an Office document
    // when one can be made in process; the engine renders that small document instead of
    // opening the whole file. The original source stays the document every cache key,
    // failure and notification names. If the condensed copy cannot be drawn, the
    // original is asked in its place before the document is given up on.
    let condensed =
        crate::engines::office_condense::family_of(&request.source).and_then(|family| {
            crate::engines::office_condense::prepare_for_hover(
                &request.source,
                family,
                &document_cache::temp_folder(),
            )
        });
    let mut condensed_guard = condensed
        .as_ref()
        .map(|path| crate::engines::supervisor::TempFileGuard::new(path.clone()));
    let mut use_condensed = condensed.is_some();

    let mut retried = false;
    loop {
        // A worker that has been given up on starts nothing. Its own engines have
        // already been ended, and a process started here would be a second engine
        // for this family beside the one the worker that replaced it is starting —
        // which is the one thing the tier does not do. What is given up for it is
        // one document's render, which is not worth a duplicate Office.
        if !is_current_worker(generation) {
            return RenderOutcome::NoEngine;
        }

        if engines.get(app_kind).is_none() {
            // One engine per family, and never a second beside one that is still
            // going: whatever this app started for this family and has not seen end
            // is ended here and waited out. A process that will not end is a preview
            // that does not render this time, which is nothing next to two Office
            // processes on the machine.
            if !engine_processes::end_recorded(app_kind.image_name()) {
                return RenderOutcome::NoEngine;
            }

            let Some(created) = Engine::create(app_kind) else {
                return RenderOutcome::NoEngine;
            };
            *engines.slot(app_kind) = Some(created);
        }

        let attempted_condensed = use_condensed;
        let input = if attempted_condensed {
            condensed.as_deref().unwrap_or(&request.source)
        } else {
            &request.source
        };
        let rendered = {
            let engine = engines
                .slot(app_kind)
                .as_mut()
                .expect("an engine was just created");
            let source = PreparedSource::new(input);
            let width = request.width.max(1);
            let height = request.height.max(1);
            let rendered = engine.render(&source.path, &target, width, height, retried);
            // The engine that was just asked is the one that was just used, so it
            // is that engine's own clock that starts again.
            engine.idle_since = Instant::now();
            source.cleanup();
            rendered
        };

        // What the renderer wrote is the answer, whatever it chose to write: the
        // file it left behind is read here and deleted, and the page is kept where
        // both engines' documents are drawn from (see `document_cache`). Reading it
        // whatever the render reported is also what keeps the scratch folder empty —
        // a file a failed export left behind is not one the next attempt is allowed
        // to find.
        let page = take_render(&target);
        if !is_current_worker(generation) {
            return RenderOutcome::NoEngine;
        }
        if let Some((kind, bytes)) = page.filter(|_| rendered) {
            document_cache::store(
                &request.source,
                OfficeEngine::MicrosoftOffice.as_str(),
                kind,
                &bytes,
            );
            return RenderOutcome::Rendered;
        }
        if attempted_condensed {
            // The synthetic copy is our input, not the document's: fall back to the
            // original on the same engine before deciding the document refused.
            use_condensed = false;
            drop(condensed_guard.take());
            continue;
        }
        if retried {
            return RenderOutcome::Refused;
        }

        // The instance that failed is let go — ended rather than asked to quit,
        // which is another call it may not answer, made worse by the wait that
        // follows an unanswered quit — and the next pass asks a new one.
        if let Some(engine) = engines.slot(app_kind).take() {
            // What is started next is not started beside it: every process it
            // recorded is waited out, and one that outlasts the wait is not
            // replaced at all.
            if !abandon_and_wait(engine) {
                return RenderOutcome::NoEngine;
            }
        }
        retried = true;
    }
}

/// Export the whole document for a pin's Full Mode viewer and keep it under the
/// `-full` cache name.
///
/// The original source is what Office opens, never the hover's condensed first-pages
/// copy: a whole document is the one thing the condensed copy deliberately is not.
/// The engine slot and the give-up rule are the same as a hover page's — one engine
/// per family and one retry on a fresh instance — and the PDF is stored only when
/// the worker is still the current one, so a worker given up on part-way cannot
/// replace a newer one's state.
fn render_whole_request(engines: &mut Engines, source: &Path, generation: u64) -> RenderOutcome {
    let Some(app_kind) = app_for(source) else {
        return RenderOutcome::NoEngine;
    };

    if cloud_files::needs_download(source) {
        return RenderOutcome::Refused;
    }
    if container_kind(source).is_none() {
        return RenderOutcome::Refused;
    }
    if held_whole_page(source).is_some() {
        return RenderOutcome::Rendered;
    }

    let Some(target) = render_target() else {
        return RenderOutcome::Refused;
    };

    let mut retried = false;
    loop {
        if !is_current_worker(generation) {
            return RenderOutcome::NoEngine;
        }

        if engines.get(app_kind).is_none() {
            if !engine_processes::end_recorded(app_kind.image_name()) {
                return RenderOutcome::NoEngine;
            }
            let Some(created) = Engine::create(app_kind) else {
                return RenderOutcome::NoEngine;
            };
            *engines.slot(app_kind) = Some(created);
        }

        let rendered = {
            let engine = engines
                .slot(app_kind)
                .as_mut()
                .expect("an engine was just created");
            let prepared = PreparedSource::new(source);
            let rendered = engine.render_whole(&prepared.path, &target);
            engine.idle_since = Instant::now();
            prepared.cleanup();
            rendered
        };

        let page = take_render(&target);
        if !is_current_worker(generation) {
            return RenderOutcome::NoEngine;
        }
        if let Some((PageKind::Pdf, bytes)) = page.filter(|_| rendered) {
            if bytes.starts_with(b"%PDF-") {
                document_cache::store(source, &whole_key(), PageKind::Pdf, &bytes);
                return RenderOutcome::Rendered;
            }
        }

        if retried {
            return RenderOutcome::Refused;
        }

        if let Some(engine) = engines.slot(app_kind).take() {
            if !abandon_and_wait(engine) {
                return RenderOutcome::NoEngine;
            }
        }
        retried = true;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_stale_generation_cannot_clear_the_current_workers_busy_marker() {
        let tracker = WorkTracker::new();

        assert!(
            tracker.begin(2, true),
            "the current worker claims the marker"
        );
        assert_eq!(tracker.busy_generation(), Some(2));

        assert!(
            !tracker.end(1),
            "a stale worker cannot clear a newer generation's marker"
        );
        assert_eq!(tracker.busy_generation(), Some(2));

        assert!(!tracker.begin(1, false), "a stale worker starts nothing");
        assert_eq!(tracker.busy_generation(), Some(2));

        assert!(
            !tracker.begin(1, true),
            "an older generation cannot overwrite a newer marker"
        );
        assert_eq!(tracker.busy_generation(), Some(2));

        assert!(tracker.end(2));
        assert_eq!(tracker.busy_generation(), None);
        assert!(!tracker.end(2), "clearing twice changes nothing");
    }

    #[test]
    fn the_shutdown_latch_blocks_starts_once_set() {
        let latch = ShutdownLatch::new();
        assert!(latch.allows_start(false));
        assert!(latch.begin_shutdown(), "the first shutdown sets the latch");
        assert!(!latch.begin_shutdown(), "a second shutdown is idempotent");
        assert!(!latch.allows_start(false), "no worker may start after it");
        assert!(!latch.allows_start(true));
    }

    #[test]
    fn watchdog_step_is_idle_then_waits_then_fires_at_the_deadline() {
        let now = Instant::now();
        let give_up = Duration::from_secs(60);

        assert_eq!(watchdog_step(None, now, give_up), WatchdogStep::Idle);

        match watchdog_step(Some((7, now)), now, give_up) {
            WatchdogStep::Wait(remaining) => {
                assert_eq!(remaining, give_up, "a fresh worker waits to its deadline");
            }
            other => panic!("expected a timed wait, got {other:?}"),
        }

        match watchdog_step(Some((7, now)), now + Duration::from_secs(59), give_up) {
            WatchdogStep::Wait(remaining) => {
                assert_eq!(remaining, Duration::from_secs(1));
            }
            other => panic!("expected the remainder, got {other:?}"),
        }

        assert_eq!(
            watchdog_step(Some((7, now)), now + give_up, give_up),
            WatchdogStep::Abandon(7),
            "the exact deadline fires"
        );
        assert_eq!(
            watchdog_step(
                Some((7, now)),
                now + give_up + Duration::from_secs(5),
                give_up
            ),
            WatchdogStep::Abandon(7)
        );
    }
}
