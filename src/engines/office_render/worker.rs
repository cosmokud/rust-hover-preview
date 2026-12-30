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

/// Thread-queue message (`WM_APP + 3`) posted by `request`, `request_whole` and `wake`; the payload
/// is empty — the work itself lives in `REQUEST` / `WHOLE_REQUESTS`.
const WM_OFFICE_RENDER: u32 = WM_APP + 3;

/// Refusal backoff window.
/// UNIT: seconds (120). `request` skips a source whose `Failure` matches its current metadata
/// (`modified`, `len`) and is younger than this; `worker_main` calls `remember_failure` for a
/// `RenderOutcome::Refused` only while the worker is current and `enabled()`.
/// WHY: a refusal is usually the document's (password, repair dialog, Protected View) and will not
/// change within seconds; `RenderOutcome::NoEngine` (Office would not start) is never remembered.
const FAILURE_BACKOFF: Duration = Duration::from_secs(120);
/// Expiry for a queued hover request.
/// UNIT: seconds (30). `worker_main` drops a taken `REQUEST` whose `requested` is older than this
/// before rendering: a render can take seconds, and by then the pointer has moved on.
const REQUEST_STALE_SECS: u64 = 30;

/// Capacity of the in-memory refusal cache `FAILURES` (`crate::cache::BoundedCache`: true LRU,
/// evicts the oldest entry when full; never persisted). WHY 64: a refusal costs only a wait before
/// the file is asked again, so 64 entries bound memory without losing useful marks.
const FAILURE_CACHE_MAX_ENTRIES: usize = 64;

/// One hover render ask. `source` stays the original document even when the engine is fed a
/// condensed copy (`render_request`); `generation` is echoed back in
/// `preview_window::notify_office_render`.
pub(super) struct RenderRequest {
    pub(super) source: PathBuf,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) generation: u64,
    pub(super) requested: Instant,
}

/// One remembered refusal: the source version it was seen for (`modified`, `len`) and when.
/// In memory only (`FAILURES`) — a refusal is not a property of the file worth keeping across runs.
/// The failed COM call itself is recorded separately, test-only, by
/// `src/engines/office_render/com.rs::last_failure` (`LAST_FAILURE`, thread-local).
struct Failure {
    modified: Option<SystemTime>,
    len: u64,
    at: Instant,
}

/// Newest hover request, newest-wins: each `request` overwrites this single cell (no queue);
/// `worker_main` takes it once per pass and drops it if older than `REQUEST_STALE_SECS`.
static REQUEST: Lazy<Mutex<Option<RenderRequest>>> = Lazy::new(|| Mutex::new(None));
/// FIFO queue of whole-document conversions requested by pins, deduplicated, kept apart from the
/// hover's newest-wins `REQUEST`: a pin asks for a file by name and its conversion must not be
/// replaced by a later hover. `take_whole_request` pops the oldest; `request_whole` refuses a
/// duplicate.
static WHOLE_REQUESTS: Lazy<Mutex<VecDeque<PathBuf>>> = Lazy::new(|| Mutex::new(VecDeque::new()));
/// Whole document the current worker is exporting: `(generation, source)`.
/// Read by `request_whole` (skips a duplicate ask for the active source), written/cleared by
/// `take_whole_request` / `finish_whole` for its generation, and taken by
/// `refuse_the_whole_in_flight` to end the pin's wait with a refusal when abandonment or
/// switch-off means no worker will finish.
static WHOLE_ACTIVE: Lazy<Mutex<Option<(u64, PathBuf)>>> = Lazy::new(|| Mutex::new(None));
/// Remembered refusals keyed by source path; see `FAILURE_BACKOFF` and
/// `FAILURE_CACHE_MAX_ENTRIES`.
static FAILURES: Lazy<Mutex<crate::cache::BoundedCache<PathBuf, Failure>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(FAILURE_CACHE_MAX_ENTRIES)));
static WORKER_HANDLE: Lazy<Mutex<Option<WorkerHandle>>> = Lazy::new(|| Mutex::new(None));
/// Serializes `start_worker`'s check-and-spawn; the spawned thread publishes `WORKER_THREAD`
/// itself, so this lock alone does not guarantee a single worker (see `worker_main`).
static WORKER_STARTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));
/// Current worker generation; bumped on worker start (`worker_main`), on abandonment
/// (`abandon_generation`) and on `shutdown`.
/// INVARIANT: every exit action and state write by a worker is gated on
/// `is_current_worker(generation)`. A worker given up on keeps running (a COM call cannot be
/// cancelled) and must never be mistaken for its replacement.
pub(super) static WORKER_GENERATION: AtomicU64 = AtomicU64::new(0);
/// Live worker thread id for `PostThreadMessageW(WM_OFFICE_RENDER)`, or `0` when there is no
/// worker to post to (callers then `start_worker`). Written by `worker_main` before COM init;
/// cleared by `abandon_generation`, `shutdown` and `WorkerRegistration::drop` (current generation
/// only).
static WORKER_THREAD: AtomicU32 = AtomicU32::new(0);

/// Grace `shutdown` gives a worker that is finishing on its own.
/// UNIT: seconds (4); past it the worker's Office processes are ended and the stuck thread is
/// detached.
const SHUTDOWN_GRACE: Duration = Duration::from_secs(4);

/// Process-wide shutdown latch (never cleared outside tests): once `begin_shutdown` sets it,
/// `request` / `request_whole` refuse to queue work and `start_worker` refuses to spawn.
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
    /// Nothing busy: wait on `WorkTracker::changed` with no timeout (zero polling).
    Idle,
    /// Wait at most this long for the give-up deadline, then re-check elapsed time.
    Wait(Duration),
    /// This generation has reached the give-up bound: abandon it.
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

/// What a worker is inside and which generation is inside it: `busy = Some((generation, started))`
/// while a blocking step runs (renders/`Engine::create` via `render_request` and
/// `render_whole_request`, and engine drops/wait-for-exit), so "the worker is stuck" is a question
/// about the whole thread rather than one call in it. The condvar lets `watchdog_main` sleep when
/// idle (zero polling) and is notified on every begin/end.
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

    /// Mark `generation` busy if it is current (checked before and under the lock) and the marker is
    /// empty or this generation's; a different generation's marker is never overwritten.
    /// `true` when the marker was set.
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

/// Drop guard for the worker thread: sets `WorkerHandle::done` and notifies `shutdown`'s
/// `wait_finished`, so a finished worker is joined rather than detached.
struct WorkerFinishSignal(Arc<(Mutex<bool>, Condvar)>);

impl Drop for WorkerFinishSignal {
    fn drop(&mut self) {
        let (lock, condvar) = &*self.0;
        *lock.lock().unwrap_or_else(|poisoned| poisoned.into_inner()) = true;
        condvar.notify_all();
    }
}

/// Whether the Office render tier may run: the `Document` gate (`PreviewType::Document.enabled()`,
/// the tray's `Preview Types -> Document` row).
/// A zero document-cache budget is not a switch: an Office document has no other preview source,
/// so its page is still rendered to be shown — it is simply not kept once the hover ends
/// (`hover_ended` -> `document_cache::hover_ended`).
pub(crate) fn enabled() -> bool {
    PreviewType::Document.enabled()
}

/// Kept first page for `source`, if one has been drawn (`document_cache::page` with
/// `OfficeEngine::MicrosoftOffice`).
/// CONTRACT: lookup only — file validation/parsing is deliberately not done here; that is
/// `src/readers/office_preview.rs::usable_page`'s job on MTA threads
/// (`src/readers/pdf_preview.rs::initialize_apartment` is `COINIT_MULTITHREADED`). This is the
/// Office STA worker; blocking it on a WinRT/PDF call would deadlock.
pub(crate) fn held_page(source: &Path) -> Option<Page> {
    document_cache::page(source, OfficeEngine::MicrosoftOffice.as_str())
}

/// Cache engine name for this tier's whole-document export:
/// `document_cache::whole_engine("microsoft_office")` -> `<engine>-full`, so the whole document
/// and the hover's first page get separate keys in the same folder.
fn whole_key() -> String {
    document_cache::whole_engine(OfficeEngine::MicrosoftOffice.as_str())
}

/// Whether this tier exports a whole document for `source` as well as a hover page: `true` for
/// every family `app_for` recognises (Word, Excel, PowerPoint).
/// Word and PowerPoint write all pages/slides as one PDF; Excel prints every printable sheet into
/// one PDF through the print pipeline, so on a machine with no printer
/// `renderers::render_excel_whole` returns `false`, the whole export is marked refused and the pin
/// keeps the hover's first page.
pub(crate) fn whole_supported(source: &Path) -> bool {
    app_for(source).is_some()
}

/// Kept whole document for `source`, if exported: the `-full` PDF a Full Mode pin hands to
/// Chromium (`src/engines/pdf_viewer.rs::viewer_pdf_for` -> `office_preview::whole_page_for`).
pub(crate) fn held_whole_page(source: &Path) -> Option<Page> {
    document_cache::page(source, &whole_key())
}

/// Whether the whole document for this version of `source` was marked refused under the `-full`
/// key (`document_cache::refused`). A pin waiting on the conversion reads it as not coming and
/// keeps the hover's first page (`src/engines/pdf_viewer.rs::whole_pdf_is_owed`).
pub(crate) fn whole_refused(source: &Path) -> bool {
    document_cache::refused(source, &whole_key())
}

/// Mark the whole conversion refused unless a whole page already landed: the mark ends a pin's
/// wait, and a page that did land is never marked over.
fn refuse_whole_if_missing(source: &Path) {
    if held_whole_page(source).is_none() {
        document_cache::refuse(source, &whole_key());
    }
}

/// Whether the kept page for `source` is narrower than one rendered for a box `width` wide would be:
/// `PageKind::Png`, not a workbook picture, and the cached export width (`document_cache::size`,
/// read from the page file's header) `< slide_export_width(width)`.
/// WHAT: only PowerPoint's slide export (PNG at `slide_export_width(width)`, clamped 640..=1920) is
/// drawn for the box; a deck first previewed on a smaller display holds a page a larger box would
/// show softer than it could — worth replacing; one already exported at the cap is not, which is
/// what stops the ask from looping.
/// NOT: the workbook used-range picture is not exported for the box at all
/// (`renderers::copy_used_range_picture`, bounded by `PICTURE_MAX_*`), so a second render would
/// write the same pixels — hence the `page_is_workbook_picture` exclusion. Word's page and Excel's
/// printed page are PDFs sized by the document, whatever box was asked for.
pub(crate) fn page_is_narrower_than(source: &Path, page: &Page, width: u32) -> bool {
    page.kind == PageKind::Png
        && !page_is_workbook_picture(source, page)
        && document_cache::size(source, OfficeEngine::MicrosoftOffice.as_str())
            .is_some_and(|(export_width, _)| export_width < slide_export_width(width))
}

/// Whether the kept page for `source` is the used-range picture a workbook is answered with where no
/// page can be exported (`renderers::copy_used_range_picture`), not a page drawn for the document.
/// WHY family test: the picture is now a PNG like a PowerPoint slide (`renderers::write_png`), so
/// `PageKind` no longer distinguishes them; `app_for(source) == Some(OfficeApp::Excel)` does, read
/// here the same way the render tier reads it. A legacy `PageKind::Bmp` always answers as a
/// workbook picture — only the old used-range code ever wrote one.
/// CALLERS: `src/readers/office_preview.rs::source_kind` places it as `SourceKind::Raster` (never
/// enlarged to the display), and `page_is_narrower_than` skips it so a larger display never asks for
/// a re-render.
pub(crate) fn page_is_workbook_picture(source: &Path, page: &Page) -> bool {
    matches!(page.kind, PageKind::Png | PageKind::Bmp)
        && (page.kind == PageKind::Bmp || app_for(source) == Some(OfficeApp::Excel))
}

/// The hover a page was drawn for is over (`document_cache::hover_ended`): at a zero cache budget
/// the held page is released and pruned now rather than lingering until the next render trims.
pub(crate) fn hover_ended(source: &Path) {
    document_cache::hover_ended(source);
}

/// Queue a hover render for `source`; newest wins (overwrites any request still waiting in
/// `REQUEST`) and returns immediately — the outcome arrives through
/// `preview_window::notify_office_render`.
/// Refuses when the tier is off or shutting down. A source refused within `FAILURE_BACKOFF`
/// answers failure at once; a stuck worker is abandoned first; otherwise `WM_OFFICE_RENDER` is
/// posted to `WORKER_THREAD` or `start_worker` is called.
pub(crate) fn request(source: &Path, width: u32, height: u32, generation: u64) {
    if !enabled() || shutting_down() {
        return;
    }

    if failed_recently(source) {
        // Nothing to wait for: report failure at once so the preview's spinner comes down instead
        // of timing out (`preview_window::notify_office_render`).
        preview_window::notify_office_render(source, generation, false);
        return;
    }

    // A worker past the give-up bound inside one piece of work is not coming back — a modal
    // Office dialog holds a COM call forever — so it is abandoned in place (its owned Office
    // processes are ended) and the request is answered by a fresh worker; one stuck document or
    // stuck quit does not wedge every document after it.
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

/// Queue a whole-document export for `source` for a pin that will open it in the PDF viewer: the
/// original file is exported whole and stored under the `-full` key (`whole_key`), never condensed
/// (`render_whole_request`).
/// Separate from `request` (hover first page, newest-wins) so a later hover cannot replace a pin's
/// conversion, and a hover's cached page is never the whole document. The queue is FIFO and
/// deduplicated (`WHOLE_REQUESTS`); an in-flight duplicate (`WHOLE_ACTIVE`) is skipped.
/// Nothing waits here; a pin polls `src/engines/pdf_viewer.rs::whole_pdf_is_owed` until the
/// conversion lands or is refused.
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

/// Pop the oldest queued whole-document request and record it as `WHOLE_ACTIVE` for `generation`,
/// so abandonment can end the right pin's wait.
/// GOTCHA: if this worker stopped being current after the pop, the source is pushed back to the
/// FRONT of the queue (preserves FIFO order).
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

/// Clear `WHOLE_ACTIVE` if it is still `(generation, source)`; a newer worker's entry is untouched.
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

/// End the pin's wait for the whole document the worker is inside: called when the worker is
/// abandoned (`abandon_generation`) or the tier is switched off (`stop_engines`, and the worker's
/// own `switched_off` pass), where the COM call cannot be cancelled and no completion will reach a
/// live worker. Takes `WHOLE_ACTIVE` and marks the source refused if no whole page landed.
fn refuse_the_whole_in_flight() {
    let source = WHOLE_ACTIVE
        .lock()
        .ok()
        .and_then(|mut active| active.take().map(|(_, source)| source));
    if let Some(source) = source {
        refuse_whole_if_missing(&source);
    }
}

/// Mark every queued whole conversion refused and drop the queue: the tier is being switched off
/// (`stop_engines` / the worker's `switched_off` pass) and will not run them. A poisoned lock
/// leaves the queue untouched.
fn refuse_queued_whole_requests() {
    let queued: Vec<PathBuf> = match WHOLE_REQUESTS.lock() {
        Ok(mut requests) => requests.drain(..).collect(),
        Err(_) => return,
    };
    for source in queued {
        refuse_whole_if_missing(&source);
    }
}

/// Remember that this version of `source` produced no page (`modified` + `len` + `at`) in
/// `FAILURES`, so `request` skips it for `FAILURE_BACKOFF`.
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

/// Stop the tier: latch shutdown (no late request can spawn a worker), wake and join the watchdog,
/// and wait up to `SHUTDOWN_GRACE` for the worker to finish on its own before joining it.
/// ORDER: latch -> notify/watchdog join -> take `WORKER_HANDLE` -> end owned Office processes if
/// work is in flight -> wait `SHUTDOWN_GRACE` -> join, or end processes + bump
/// `WORKER_GENERATION` + clear `WORKER_THREAD` + detach; always remove this run's state file.
/// WHY detach a stuck worker: a COM call into Office cannot be cancelled, and waiting on it would
/// hold app exit for as long as Office takes. `end_owned_office` ends only processes this app
/// started (recorded in `engine_processes`), never an instance the user is working in.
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

    // The worker is still inside a call that cannot be cut short — a modal Word dialog during Quit,
    // say. End what it started, mark its generation stale and detach it (it dies with the process).
    end_owned_office();
    WORKER_GENERATION.fetch_add(1, Ordering::AcqRel);
    let thread = WORKER_THREAD.load(Ordering::Acquire);
    let _ = WORKER_THREAD.compare_exchange(thread, 0, Ordering::AcqRel, Ordering::Acquire);
    drop(worker.handle);
    crate::app::engine_processes::remove_own_state_file();
}

/// Let go of every Office engine at once when the Office tier is switched off: mark the in-flight
/// and queued whole conversions refused, end owned Office processes (`end_owned_office`), and wake
/// the worker to clear its slots.
/// WHY processes are ended here, not by the worker: they are this process's children, and the tray
/// is another process (`src/app/seam.rs::PreviewMessage::StopEngines`, handled in
/// `src/ui/preview_window/event_loop.rs`) — a tray that ended them would end nothing. The worker's
/// `drop_all` pass is the tidy half (slots cleared, COM objects released on the apartment that
/// made them); a worker stuck inside an uncuttable call would hold a process forever, so the
/// processes go whether it looks or not. Bounded wait: `end_owned_office` -> `end_recorded`
/// terminates each recorded Office process and waits up to `PROCESS_GONE_WAIT` (2 s) per image; no
/// COM call is made.
pub(crate) fn stop_engines() {
    refuse_the_whole_in_flight();
    refuse_queued_whole_requests();
    end_owned_office();
    wake();
}

/// Wake the worker so it re-reads its slots and its kept engines' idle clocks: called on a config
/// reload (`src/ui/preview_window/event_loop.rs::apply_config_reload_diff`), a local preview
/// changing (`requests.rs::note_the_shown_hover`, `pin_window.rs`) and in `shutdown`; `request` /
/// `request_whole` post the same message themselves.
/// Nothing is put down for it — the worker reads state itself — and a worker that is not running
/// has nothing to wake. Posts `WM_OFFICE_RENDER` to `WORKER_THREAD`.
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

/// Whether the worker has been inside one work marker longer than the give-up bound
/// (`config::config::engine_give_up` from `engine_give_up_seconds` in `config.ini`, default 60 s,
/// clamped 1..=3600). Blocking work is not only renders: quitting an engine is another COM call,
/// and an Office dialog holds any of them until dismissed.
fn work_is_stuck() -> bool {
    WORK_TRACKER.is_stuck(engine_give_up())
}

/// If a worker is busy, stop counting on that generation: `abandon_generation(generation, true)`
/// claims it only if it is past the give-up bound, then ends the Office processes it started.
/// The thread itself is left where it is: it is inside a COM call nothing can cancel, and what it
/// holds is one document's render, which is not worth the tier. Its generation is moved on so
/// everything it does on the way out (clearing the thread id, dropping engines) is gated on
/// `is_current_worker`, which is now false.
fn abandon_worker() {
    if let Some(generation) = WORK_TRACKER.busy_generation() {
        abandon_generation(generation, true);
    }
}

/// Abandon `generation` once: only when it is the busy generation, is the current worker, and (if
/// `only_if_stuck`) is past `engine_give_up()`.
/// Claims by moving `WORKER_GENERATION` to `generation + 1`, clearing `WORKER_THREAD` if it still
/// holds the old tid and clearing the busy marker, then refusing the in-flight whole export and
/// ending owned Office processes. Returns `true` only when claimed; a busy marker whose generation
/// is no longer current is just cleared, `false`.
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

/// Spawn `watchdog_main` unless shutting down or the existing handle is still running.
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

/// Proactive stuck-worker watchdog: sleeps on `WorkTracker::changed` with no timeout while idle and
/// one timed wait to the give-up deadline while a worker is inside work (`watchdog_step`). Exits
/// once `shutting_down()` (`shutdown` notifies the condvar after latching).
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

/// Whether `source` is in `FAILURES` for its current metadata (`modified` + `len`) and the mark is
/// younger than `FAILURE_BACKOFF`.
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

/// Outcome of one render request (`render_request` / `render_whole_request`).
/// Only `Refused` is remembered against the source (`worker_main` -> `remember_failure` when the
/// worker is current and the tier enabled): a refusal is the document's, while `NoEngine` is the
/// machine's and says nothing about the file.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum RenderOutcome {
    /// The page is in the cache (`document_cache::store`).
    Rendered,
    /// Office was asked and gave no page (or a pre-render gate refused the file).
    Refused,
    /// No engine could be asked: the family has none, Office would not start, an old family process
    /// would not end, or this worker is no longer current.
    NoEngine,
}

/// Spawn the worker thread and store its `WorkerHandle` (join handle + finish signal), unless
/// shutting down or `WORKER_THREAD` already names a worker. `WORKER_STARTING` serializes
/// concurrent callers; the new thread publishes `WORKER_THREAD` itself (see `worker_main`).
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

/// The engine thread: an apartment-threaded COM thread (`COINIT_APARTMENTTHREADED`) with a message
/// pump.
/// WHY STA: Office automation is OLE automation, and OLE automation is apartment-bound — calls
/// marshal back into this thread, which must pump messages for them to be delivered. Contrast the
/// WinRT PDF reader threads, initialized `COINIT_MULTITHREADED`
/// (`src/readers/pdf_preview.rs::initialize_apartment`).
fn worker_main() {
    if shutting_down() {
        return;
    }

    // Which worker this is. A worker given up on keeps running; every exit action is gated on
    // `is_current_worker(generation)`, so it cannot take the place of its replacement.
    let generation = WORKER_GENERATION.fetch_add(1, Ordering::AcqRel) + 1;

    // Publish the thread id before any expensive init: `request` / `request_whole` / `wake` read
    // `WORKER_THREAD` to choose post-vs-spawn. Publishing after `CoInitializeEx` (which loads DLLs)
    // left a window where this thread existed but reported absent, so a request in it started a
    // second worker. Two workers do not lose the render (the request waits in its slot), but they
    // race to store their ids, and the loser can leave a dead thread's id in the slot.
    unsafe {
        WORKER_THREAD.store(GetCurrentThreadId(), Ordering::Release);

        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
        // The thread's message queue must exist before another thread can post to it, and it exists
        // only once something has asked for it. A post arriving before this is refused by the
        // system and costs nothing: the request it announced is already in `REQUEST` /
        // `WHOLE_REQUESTS`, taken on this loop.
        let mut message = MSG::default();
        let _ = PeekMessageW(&mut message, None, 0, 0, PM_REMOVE);
    }

    // The thread id is handed back however this thread ends, a panic included: a stale id would
    // keep later requests posted to a thread that is gone, leaving the tier never answering again.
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
            // A panic inside one document's render is that document's failure, not the tier's: map
            // it to `Refused` and keep the thread alive for the next hover.
            let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                render_request(&mut engines, &request, generation)
            }))
            .unwrap_or(RenderOutcome::Refused);
            end_work(generation);

            match outcome {
                // Page stored and cache trimmed by `document_cache::store`; nothing to remember.
                RenderOutcome::Rendered => {}
                // Remembered against the source so the next hover skips it for `FAILURE_BACKOFF` —
                // unless this worker is stale or the tier was switched off (a refusal there came
                // from engines being ended under the render, not from the document).
                RenderOutcome::Refused => {
                    if is_current_worker(generation) && enabled() {
                        remember_failure(&request.source);
                    }
                }
                // Machine-side failure: not remembered, the next hover asks again.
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

        // Nothing to do. Let go of any engine past its own idle clock (`idle_since` per family, so the
        // most recently asked family outlives the others) and end this thread with the last of them:
        // an app left alone keeps no Office process and no polling thread. Dropping an engine is a
        // COM call (`Quit`), so it runs inside the work marker like the rest.
        //
        // When the tier is switched off every engine goes at once (`drop_all`), which is also what
        // clears these slots after `stop_engines` ended the processes from outside — otherwise this
        // side would hold COM objects over dead processes. A hover would not ask again anyway:
        // `request` checks `enabled()` before queueing.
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

    // Whatever engines are left are let go the same way, inside the work marker. An abandoned worker
    // still drops its own engines with abandonment semantics (`Engines::abandon_and_drop_all`:
    // `Engine::abandon` ends owned processes; attached instances are only restored) but must not
    // touch the busy marker or any state the replacement worker owns.
    if !engines.is_empty() {
        if is_current_worker(generation) {
            begin_work(generation);
            engines.drop_all();
            end_work(generation);
        } else {
            engines.abandon_and_drop_all();
        }
    }

    // A request that arrived while this thread was winding down would otherwise sit in its slot
    // with nobody to run it. Only the current worker may hand it on — an abandoned thread calling
    // `start_worker` would race its replacement — so it clears `WORKER_THREAD`, re-checks
    // `REQUEST` / `WHOLE_REQUESTS`, and starts a worker while `crate::RUNNING` and not shutting down.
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

/// Clears `WORKER_THREAD` on drop when `generation` is still the current worker (normal exit or
/// unwind); a stale worker must not clear its replacement's id.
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

/// Drain every message from this thread's queue (`PeekMessageW(PM_REMOVE)`, `TranslateMessage`,
/// `DispatchMessageW`). There is no window to dispatch to; the pump exists so COM callbacks that
/// Office makes back into this thread are delivered while it waits.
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

/// Wait until a message arrives or `milliseconds` have passed; `None` waits untimed
/// (`u32::MAX` ms).
/// GOTCHA: `MWMO_INPUTAVAILABLE` makes messages already in the queue count; `QS_ALLINPUT` covers
/// posted and sent messages.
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

/// Wait until the next kept engine may be let go, or untimed when nothing is owed
/// (`Engines::next_idle_in`, capped at `u32::MAX - 1` ms). A new request, a changed setting, a local
/// preview changing and shutdown all post `WM_OFFICE_RENDER` to wake this wait.
fn wait_for_the_next_idle_expiry(next: Option<Duration>) {
    let wait = next.map(|left| left.as_millis().min((u32::MAX - 1) as u128) as u32);
    wait_for_message_for(wait);
}

/// Abandon an engine that failed a render and wait out every process it recorded.
/// `Engine::abandon` ends owned processes via `engine_processes::terminate_owned` instead of
/// calling COM `Quit`; an attached user instance is only restored (`Engine::drop`).
/// CONTRACT: `true` when a new instance may be started — attached (the user's own), or every
/// recorded owned pid exited within `wait_for_exit` (2 s each). `false` when an owned engine has no
/// recorded pid/start time (activation still starting or unreadable) or a process outlives the
/// wait: starting a second engine beside it would be a duplicate Office.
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

    // The gate every loader asks before it reads: a document whose content is still in the cloud
    // would be downloaded by opening it, and this engine is no exception.
    if cloud_files::needs_download(&request.source) {
        return RenderOutcome::Refused;
    }

    // The name got the file here; the header decides what it is. A file that is not a zip-OOXML or
    // OLE container is not worth an Office start (`src/formats/office_formats.rs::container_kind`).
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

    // A hover's page is drawn from a condensed first-pages copy of the document when
    // `office_condense::prepare_for_hover` can make one in process; the engine opens that small
    // copy instead of the whole file. The original `request.source` remains the name for every
    // cache key, failure mark and notification. If the condensed copy cannot be drawn, the original
    // is tried in its place on the same engine before the document is refused.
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

    // A failed instance is given up on and the render retried once on a fresh one, whether it was
    // made for this request or kept warm: a refusal can belong to the instance rather than the
    // document (still starting, license expired mid-session, lost automation state — see
    // `Engine::abandon`), and a fresh instance answers where the old would not. The failed instance
    // is abandoned (owned processes ended, no `Quit`) rather than asked again. Once only, so a
    // document that can never render is not retried on every hover.
    let mut retried = false;
    loop {
        // A worker given up on starts nothing: its engines were already ended, and a process started
        // here would be a second engine of this family beside the replacement worker's — the one
        // thing the tier avoids. What a stale worker loses is one document's render.
        if !is_current_worker(generation) {
            return RenderOutcome::NoEngine;
        }

        if engines.get(app_kind).is_none() {
            // One engine per family, never a second beside one still running: whatever this app
            // started for this family and has not seen exit is ended and waited out
            // (`engine_processes::end_recorded`, up to `PROCESS_GONE_WAIT` 2 s). A process that will
            // not end means no render this time — better than two Office processes on the machine.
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
            // The engine just asked is the one just used: restart that engine's own idle clock.
            engine.idle_since = Instant::now();
            source.cleanup();
            rendered
        };

        // `take_render` reads and deletes every candidate file the renderer could have written
        // (`.pdf`, `.png`, leftover `.png.writing`) whether or not `rendered` reported success, so
        // nothing a failed export left behind is found by the next attempt; the page is stored in
        // the shared document cache (`src/engines/document_cache.rs`) only when `rendered` is true.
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
            // The condensed copy is this app's synthetic input, not the document: fall back to the
            // original on the same engine before deciding the document was refused.
            use_condensed = false;
            drop(condensed_guard.take());
            continue;
        }
        if retried {
            return RenderOutcome::Refused;
        }

        // Let the failed instance go by ending it (`Engine::abandon` -> `terminate_owned`) rather
        // than asking it to `Quit`, another COM call it may not answer; the next pass creates a
        // fresh one.
        if let Some(engine) = engines.slot(app_kind).take() {
            // Do not start the next one beside it: every process it recorded is waited out, and one
            // that outlives the wait means no replacement at all (`NoEngine`).
            if !abandon_and_wait(engine) {
                return RenderOutcome::NoEngine;
            }
        }
        retried = true;
    }
}

/// Export the whole document for a pin's Full Mode viewer and store it under the `-full` key
/// (`whole_key`).
/// Opens the original `source` only, never the hover's condensed first-pages copy (a whole
/// document is exactly what the condensed copy is not), and stores only `PageKind::Pdf` bytes
/// starting with `%PDF-`.
/// The engine slot and retry rule match `render_request`: one engine per family and one retry on a
/// fresh instance. The store happens only when the worker is still current after `take_render`, so
/// a worker abandoned mid-export cannot overwrite a newer one's state.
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
