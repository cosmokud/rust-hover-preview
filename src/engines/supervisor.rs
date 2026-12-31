//! Shared control layer for out-of-process engine adapters: one newest-wins worker thread per
//! adapter (`Worker`), an in-flight run table (`Adapter` -> `InFlight`), and bounded-run helpers
//! (`wait`, `end_descendants`, strict budget reads, `TempFileGuard`/`TempDirGuard`).
//!
//! WHY worker threads: callers are the preview loop, and a launch or wait on that loop is a hover
//! that never comes up. `Worker::request` returns at once; the answer lands in the adapter's
//! page/refusal state or on the preview channel (`src/ui/preview_window/requests.rs::notify_magick_ready`,
//! `notify_peazip_ready`). CONTRACT: a slot is newest-wins, not a queue — `request` replaces any
//! waiting work because the pointer is on one file and the newest hover is the one worth answering.
//!
//! WHY a `Worker` per adapter (no shared seat): one run past its bound must stall only its own
//! engine; a shared worker would let one adapter's hung run block the other three.
//! XREF: `Adapter` covers `src/engines/imagemagick_render.rs`, `src/engines/peazip_render.rs`,
//! `src/engines/calibre_render.rs`, `src/engines/libreoffice_render.rs` (the only one with an
//! idle hook; keeps a warm engine). `src/engines/cli_office_render.rs` shares `Worker` without an
//! `Adapter` entry (no in-flight record, no `end_hung`). `src/engines/office_render/worker.rs` is
//! excluded: in-process COM STA worker signalled by `PostThreadMessageW` rather than a condvar, and
//! a worker inside a COM call cannot be ended by a caller — it is abandoned (`abandon_worker`) with
//! its generation bumped, so it is not a process this module could own.
//!
//! Give-up bound: `config::config::engine_give_up()` (`engine_give_up_seconds` in `config.ini`;
//! UNIT: seconds, default 60, clamp 1..=3600 in
//! `src/config/config/defaults.rs::sanitize_engine_give_up_secs`), shared by every adapter. It is
//! a hard stop, not a trim: `wait` ends descendants via `engine_processes::terminate_verified` then
//! `Child::kill`; `end_hung` ends the in-flight pid — a recorded engine (`calibre_render`,
//! `libreoffice_render`) through `engine_processes::terminate_owned`, an adopt-only engine child
//! (`imagemagick_render`, `peazip_render`) through `terminate_verified` with the image + start
//! time `begin` captured. Requests are type-erased (`Box<dyn FnOnce()>`), so the adapter's request
//! shape stays in its closure and the supervisor never encodes payload shapes.

use crate::app::engine_processes;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::ffi::OsStr;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::process::{Child, Command, ExitStatus};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Condvar, Mutex};
use std::time::{Duration, Instant};

/// Typed keys for the four out-of-process adapters, so one adapter's run can never be read or
/// ended under another's key. `office_render` and `cli_office_render` are not variants (see
/// module docs).
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub enum Adapter {
    LibreOffice,
    ImageMagick,
    PeaZip,
    Calibre,
}

/// One unit of work for a worker: the adapter's own closure, so request shapes stay out of the
/// supervisor (see module docs).
type Work = Box<dyn FnOnce() + Send + 'static>;

/// One adapter's single worker thread: a one-slot newest-wins mailbox, its condvar signal, the
/// spawn latch, and an optional idle hook run only while the slot is empty.
pub struct Worker {
    slot: Mutex<Option<Work>>,
    ready: Condvar,
    started: AtomicBool,
    /// Idle hook and its re-look interval, run only when `take()` found the slot empty (never
    /// while work is in hand — a work in hand is a hover waiting on it). `None` for adapters with
    /// nothing between runs (`ImageMagick`, `PeaZip`, `Calibre`, `cli_office_render`); `Some` only
    /// for `src/engines/libreoffice_render.rs::on_idle`, which releases an expired kept engine and
    /// returns `Some(KEPT_IDLE_TICK)` while one is kept under `Away`/`Seconds(n)`; `None` (wait on
    /// the slot alone) when none is kept or the setting is `Indefinite`.
    on_idle: Option<fn() -> Option<Duration>>,
}

impl Worker {
    /// Build a worker for one adapter; `on_idle` is its between-runs hook (`None` = none).
    pub fn new(on_idle: Option<fn() -> Option<Duration>>) -> Self {
        Self {
            slot: Mutex::new(None),
            ready: Condvar::new(),
            started: AtomicBool::new(false),
            on_idle,
        }
    }

    /// Put work in the slot, replacing any waiting work (newest-wins, not a queue), then ensure
    /// the thread is up (`wake`).
    /// WHY newest-wins: the pointer is on one file; a file whose hover has gone is one nobody is
    /// waiting for. Same rule as the loader's one-slot mailbox
    /// (`src/ui/preview_window/load_dispatch.rs::queue_load_request` / `spawn_load_worker`, which
    /// cancels and replaces the pending `LoadRequest`).
    pub fn request(&'static self, work: impl FnOnce() + Send + 'static) {
        if let Ok(mut slot) = self.slot.lock() {
            *slot = Some(Box::new(work));
        }

        self.wake();
    }

    /// Ensure the worker thread exists, and notify it in case it is already waiting.
    /// ORDER: `notify_all` first, spawn second — a waiting thread must be woken by the signal; a
    /// thread not yet waiting checks its slot before waiting, so no request is lost either way.
    /// CONTRACT: one thread per `Worker`, spawned once (`started` swap, AcqRel); idle between runs
    /// costs only the condvar wait. Production reaches this via [`Worker::request`]; tests call it
    /// directly to start an idle-hook worker with an empty slot.
    fn wake(&'static self) {
        self.ready.notify_all();

        if self.started.swap(true, Ordering::AcqRel) {
            return;
        }

        std::thread::spawn(move || self.run());
    }

    /// Worker loop: take one work at a time and run it; never exits on its own (an idle worker is
    /// a condvar wait costing nothing).
    /// INVARIANT: work panics are contained here (`catch_unwind`), so one file's failure cannot
    /// kill the thread for later hovers (same containment as the loader's `spawn_load_worker` in
    /// `src/ui/preview_window/load_dispatch.rs`). Adapters whose work must still notify a waiting
    /// hover (`imagemagick_render`, `peazip_render`) also `catch_unwind` inside the work so the
    /// refusal/answer is sent; this outer guard preserves only the thread.
    fn run(&'static self) {
        while let Some(work) = self.next() {
            let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(work));
        }
    }

    /// Take waiting work, else run the idle hook and wait; loops until work arrives.
    fn next(&self) -> Option<Work> {
        loop {
            // INVARIANT: the slot lock is not held across `on_idle` (nor across `wait`, which
            // locks it itself): the hook can take a second and may call `request`, which locks the
            // slot — the lock a hover puts its request down through.
            if let Some(work) = self.take() {
                return Some(work);
            }

            let wait = self.on_idle.and_then(|on_idle| on_idle());

            self.wait(wait);
        }
    }

    fn take(&self) -> Option<Work> {
        match self.slot.lock() {
            Ok(mut slot) => slot.take(),
            // A poisoned lock still guards the same slot; recover it rather than lose the worker
            // over a panic.
            Err(poisoned) => poisoned.into_inner().take(),
        }
    }

    /// Wait on the slot until it is non-empty or `wait_for` elapses; `None` waits on the slot
    /// alone. The result is ignored: an expired bound only makes `next` loop and re-run the idle
    /// hook (`on_idle` owns the adapter's between-runs expiry).
    /// GOTCHA: the wait condition is checked under the slot lock — a request put down between the
    /// last `take()` and this wait (inside `on_idle`) signalled a thread not yet waiting, so
    /// nothing woke it; the predicate sees the non-empty slot and returns at once instead of
    /// sleeping out the tick.
    fn wait(&self, wait_for: Option<Duration>) {
        let slot = self
            .slot
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        match wait_for {
            Some(limit) => {
                let _ = self
                    .ready
                    .wait_timeout_while(slot, limit, |slot| slot.is_none());
            }
            None => {
                drop(self.ready.wait_while(slot, |slot| slot.is_none()));
            }
        }
    }

    /// Test hook: take any waiting work and report whether there was any. Adapters' tests call it
    /// after `request` with a name their own list rejects and assert `false`
    /// (`queues_nothing_for_a_name_it_does_not_read` in the adapter test modules).
    #[cfg(test)]
    pub(crate) fn take_queued(&'static self) -> bool {
        self.take().is_some()
    }
}

// ---------------------------------------------------------------- the run in flight

/// One adapter's in-flight run: source path, child pid, identity captured at `begin`, start
/// instant.
/// CONTRACT: this table is only the query/identity handoff for `running_source`, `hung` and
/// `end_hung`; process records, identity re-verification (image + start time) and termination
/// belong to `src/app/engine_processes.rs` (`terminate_owned`, `terminate_verified`), never a bare
/// pid kill.
/// WHY `image`/`created`: `imagemagick_render` and `peazip_render` only `adopt` their children
/// into the job object (no disk record), so `terminate_owned` has no record to re-verify for them;
/// capturing the live child's executable file name and start time at `begin` gives `end_hung` the
/// expected identity `terminate_verified` checks before killing.
/// Keyed by `Adapter`: one entry per adapter, one table shared by all four.
struct InFlight {
    source: PathBuf,
    pid: u32,
    /// Executable file name of `pid` (`QueryFullProcessImageNameW`), `None` when unreadable.
    image: Option<String>,
    /// Start time of `pid` in FILETIME ticks (`process_created`), `None` when unreadable or 0.
    created: Option<u64>,
    started: Instant,
}

static IN_FLIGHT: Lazy<Mutex<HashMap<Adapter, InFlight>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Test-only lock serializing every test that writes `IN_FLIGHT`: one process-wide keyed table
/// means a test in one adapter's module starting a run under its key writes the entry another
/// module's test asserts empty (e.g. `a_run_is_said_to_be_what_it_is_and_forgotten_when_it_stops`
/// checking `running_source(Adapter::ImageMagick)` while an `imagemagick_render` test's run is in
/// flight). Paired with `src/app/engine_processes.rs::STAND_IN` (process-wide `ping.exe`
/// stand-ins); taken by tests in this module, `src/engines/imagemagick_render/tests.rs`,
/// `src/engines/libreoffice_render/tests.rs`, `src/engines/peazip_render.rs`. Held for one test.
#[cfg(test)]
pub(crate) static IN_FLIGHT_TAKEN: Mutex<()> = Mutex::new(());

/// Publish `adapter`'s in-flight run (`source`, `pid`, start `Instant`) for threads that detect a
/// hung run (`hung`/`end_hung`) or dedupe a request (`running_source`) while the worker waits.
/// ORDER: the child's identity (`image_path_of` -> file name, `process_created`) is read before
/// the table lock is taken; it is captured once here, right after spawn, so `end_hung` verifies
/// the process this run started and never a recycled pid.
pub fn begin(adapter: Adapter, source: &Path, pid: u32) {
    let image = engine_processes::image_path_of(pid)
        .and_then(|path| Path::new(&path).file_name()?.to_str().map(str::to_string));
    let created = engine_processes::process_created(pid).filter(|&created| created != 0);

    if let Ok(mut in_flight) = IN_FLIGHT.lock() {
        in_flight.insert(
            adapter,
            InFlight {
                source: source.to_path_buf(),
                pid,
                image,
                created,
                started: Instant::now(),
            },
        );
    }
}

/// Clear `adapter`'s in-flight record when its run has ended. Nothing is killed here: `end_hung`
/// is the killing path, and a finished run has nothing left to end.
pub fn stop(adapter: Adapter) {
    if let Ok(mut in_flight) = IN_FLIGHT.lock() {
        in_flight.remove(&adapter);
    }
}

/// `adapter`'s in-flight source path, if any.
/// CONTRACT: callers drop a request for this exact path (the in-flight run already covers it);
/// a request for another path replaces whatever waits in the worker's one slot.
pub fn running_source(adapter: Adapter) -> Option<PathBuf> {
    IN_FLIGHT
        .lock()
        .ok()?
        .get(&adapter)
        .map(|run| run.source.clone())
}

/// One in-flight run that has outrun `give_up`: its pid plus the identity `begin` captured.
struct HungRun {
    pid: u32,
    image: Option<String>,
    created: Option<u64>,
}

/// `adapter`'s in-flight run once its elapsed time has reached `give_up`, with the identity
/// captured at `begin`.
fn hung_run(adapter: Adapter, give_up: Duration) -> Option<HungRun> {
    let in_flight = IN_FLIGHT.lock().ok()?;
    let run = in_flight.get(&adapter)?;
    if !outran(run.started, give_up) {
        return None;
    }

    Some(HungRun {
        pid: run.pid,
        image: run.image.clone(),
        created: run.created,
    })
}

/// Pid of `adapter`'s in-flight run once its elapsed time has reached `give_up`, else `None`.
/// WHY it returns the pid instead of ending: `src/engines/libreoffice_render.rs::end_hung_engine`
/// must first release the kept engine (`let_go`, which ends the engine child behind the
/// launcher) before ending the recorded launcher pid itself.
pub fn hung(adapter: Adapter, give_up: Duration) -> Option<u32> {
    hung_run(adapter, give_up).map(|run| run.pid)
}

/// End `adapter`'s in-flight run if it has outrun `give_up`.
/// CONTRACT: a recorded engine (`calibre_render`, `libreoffice_render` — the adapters that call
/// `engine_processes::record`) goes through `engine_processes::terminate_owned(pid)`, which
/// re-verifies the recorded image + start time and forgets the record once gone. An adopt-only
/// engine child (`imagemagick_render`, `peazip_render` — `adopt` without a record) has nothing for
/// `terminate_owned` to verify, so it is ended by `engine_processes::terminate_verified(pid,
/// image, Some(created))` using the identity `begin` captured; a missing image or start time is
/// never killed by pid alone. `imagemagick_render`/`peazip_render` must still `begin` right after
/// spawn or this path has no identity to check.
/// GOTCHA: does not clear the in-flight entry; when the pid was killed, the worker's `wait` sees
/// the child exit and returns `Some(status)` (not its own timeout `None`), and the adapter then
/// calls `stop`.
pub fn end_hung(adapter: Adapter, give_up: Duration) {
    let Some(run) = hung_run(adapter, give_up) else {
        return;
    };

    if engine_processes::recorded_created(run.pid).is_some() {
        // `terminate_owned` re-verifies the recorded image + start time before killing (never
        // kill by pid alone; see `src/app/engine_processes.rs::terminate_owned`).
        engine_processes::terminate_owned(run.pid);
        return;
    }

    // Adopt-only child: re-verify the image file name and start time captured at `begin`.
    if let (Some(image), Some(created)) = (run.image.as_deref(), run.created) {
        engine_processes::terminate_verified(run.pid, image, Some(created));
    }
}

/// Whether a run that began at `started` has used up its `give_up` bound (`elapsed >= give_up`).
fn outran(started: Instant, give_up: Duration) -> bool {
    started.elapsed() >= give_up
}

/// Start a child command with `CREATE_NO_WINDOW` via `engine_processes::hidden_command`.
pub fn hidden_command(program: impl AsRef<OsStr>) -> Command {
    engine_processes::hidden_command(program)
}

/// Read `reader` strictly within `budget` bytes.
/// CONTRACT: `Some(bytes)` with `len <= budget`; `None` on read error or when a `budget + 1` byte
/// exists (overflow rejected, never truncated). Uses `budget.saturating_add(1)` as the read cap.
pub fn read_stdout_within_budget<R: Read>(reader: R, budget: u64) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    let limit = budget.saturating_add(1);
    reader.take(limit).read_to_end(&mut bytes).ok()?;
    if bytes.len() as u64 > budget {
        return None;
    }
    Some(bytes)
}

/// Read file `path` strictly within `budget` bytes.
/// CONTRACT: metadata size > `budget` -> `None` (unreadable metadata counts as `u64::MAX`);
/// otherwise delegates to `read_stdout_within_budget` (which also rejects a grown file).
pub fn read_file_within_budget(path: &Path, budget: u64) -> Option<Vec<u8>> {
    let size = std::fs::metadata(path).map_or(u64::MAX, |meta| meta.len());
    if size > budget {
        return None;
    }
    let file = std::fs::File::open(path).ok()?;
    read_stdout_within_budget(file, budget)
}

/// RAII staged-file guard: removes the file on drop, including every early-return/error path.
pub struct TempFileGuard(PathBuf);

impl TempFileGuard {
    pub fn new(path: PathBuf) -> Self {
        Self(path)
    }

    pub fn path(&self) -> &Path {
        &self.0
    }
}

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        let _ = std::fs::remove_file(&self.0);
    }
}

/// RAII stage-directory guard: removes the directory tree on drop, success or early return alike.
pub struct TempDirGuard(PathBuf);

impl TempDirGuard {
    pub fn new(path: PathBuf) -> Self {
        Self(path)
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// End `child`'s descendant processes, verified by image and start time, before `wait` kills
/// `child` itself.
/// WHY: converters launched through a launcher leave grandchildren — Calibre `ebook-convert.exe`,
/// ONLYOFFICE `docbuilder.exe`, ArtCraft `wordcraft-cli.exe`/`gridcraft-cli.exe`/
/// `deckcraft-cli.exe`, `magick.exe`, PeaZip's bundled archivers, LibreOffice's `soffice.exe` —
/// which hold output files and the stdout pipe open past the give-up.
/// ORDER: `engine_processes::descendants_of(pid, created)` yields deepest first, including only
/// children with `created >= parent created` and `created != 0`; each is `terminate_verified`,
/// then all are `wait_until_gone` under one shared 2 s deadline so their pipes are released.
/// GOTCHA: parent start time is `process_created(pid)` else `recorded_created(pid)` else `0`.
fn end_descendants(child: &Child) {
    let pid = child.id();
    let created = engine_processes::process_created(pid)
        .or_else(|| engine_processes::recorded_created(pid))
        .unwrap_or(0);
    let descendants = engine_processes::descendants_of(pid, created);

    for fact in &descendants {
        engine_processes::terminate_verified(fact.pid, &fact.image, Some(fact.created));
    }

    let deadline = Instant::now() + Duration::from_secs(2);
    for fact in &descendants {
        let left = deadline.saturating_duration_since(Instant::now());
        engine_processes::wait_until_gone(fact.pid, Some(fact.created), left);
    }
}

/// Wait for `child` up to `give_up`, polling every `poll`.
/// CONTRACT: `Some(status)` when the child exited inside the bound; `None` when the bound ran out
/// (or `try_wait` errored), after `end_descendants(child)`, `child.kill()` and reaping the child.
/// `None` means this app gave up on the run, so its answer is not believed; `.is_some()` is the
/// pass/fail question, the `ExitStatus` is for callers that need the exit (e.g. a listing whose
/// report was parsed before a bad exit).
/// UNIT: `give_up` comes from `config::config::engine_give_up` in every adapter; `poll` is
/// per-adapter (`CONVERSION_POLL`, `LISTING_POLL`) because each tool's run shape differs.
/// GOTCHA: a child killed from outside via `end_hung` surfaces here as `Some(status)` (its
/// `try_wait` `Ok(Some(status))` arm), not `None` — the `None` branch is this loop's own deadline
/// or a `try_wait` error.
pub fn wait(child: &mut Child, give_up: Duration, poll: Duration) -> Option<ExitStatus> {
    let deadline = Instant::now() + give_up;

    loop {
        match child.try_wait() {
            Ok(Some(status)) => return Some(status),
            Ok(None) if Instant::now() < deadline => std::thread::sleep(poll),
            _ => {
                end_descendants(child);
                let _ = child.kill();
                let _ = child.wait();
                return None;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::atomic::AtomicUsize;
    use std::sync::{mpsc, OnceLock};

    /// Idle-hook tick used by workers in these tests.
    /// UNIT: seconds (1).
    const IDLE_TICK: Duration = Duration::from_secs(1);

    /// Test-local leaked worker: newest-wins is per slot, so tests must not share one.
    fn worker() -> &'static Worker {
        Box::leak(Box::new(Worker::new(None)))
    }

    /// Newest-wins contract: work runs on the worker thread (not the caller's); a request waiting
    /// when a newer one arrives is replaced and never runs.
    /// ORDER: the first work blocks the worker inside `held.recv()` until both later requests are
    /// down, so the thread cannot observe the slot between them.
    #[test]
    fn takes_the_newest_request_and_leaves_nothing_of_the_one_before_it() {
        let worker = worker();
        let (ran, seen) = mpsc::channel::<&'static str>();
        let (replaced, replaced_ran) = (ran.clone(), ran.clone());

        // Holds the worker inside the first work until both later requests are put down.
        let (holding, held) = mpsc::channel::<()>();
        worker.request(move || {
            let _ = ran.send("holding");
            let _ = held.recv();
        });
        assert_eq!(
            seen.recv().expect("the first request is taken up"),
            "holding",
            "the request that was put down is run"
        );

        worker.request(move || {
            let _ = replaced_ran.send("replaced");
        });
        worker.request(move || {
            let _ = replaced.send("newest");
        });

        let _ = holding.send(());

        // Timeout, not plain `recv`: proves no other work runs after "newest".
        assert_eq!(
            seen.recv_timeout(Duration::from_secs(5))
                .expect("the newest request"),
            "newest",
            "what was waiting is taken up in place of the one before it"
        );
        assert!(
            seen.recv_timeout(Duration::from_millis(200)).is_err(),
            "and the request that was replaced is not run afterwards"
        );
    }

    /// Panic containment: a panicking work does not kill the worker thread; the next request runs.
    #[test]
    fn takes_the_thread_on_a_panic_and_keeps_going() {
        let worker = worker();
        let (ran, seen) = mpsc::channel::<&'static str>();

        worker.request(|| panic!("a run that failed"));
        worker.request(move || {
            let _ = ran.send("after");
        });

        assert_eq!(
            seen.recv_timeout(Duration::from_secs(5))
                .expect("the next request"),
            "after",
            "a work that panicked does not take the thread with it"
        );
    }

    /// Idle hook runs only while the slot is empty, never while work is in hand; `wake` with an
    /// empty slot starts the thread so the hook runs without queuing work.
    #[test]
    fn does_an_adapters_own_tick_only_while_its_slot_is_empty() {
        let worker: &'static Worker = Box::leak(Box::new(Worker::new(Some(tick))));
        worker.wake();

        while TICKS.load(Ordering::Acquire) == 0 {
            std::thread::sleep(Duration::from_millis(10));
        }

        let (holding, held) = mpsc::channel::<()>();
        let at_start = TICKS.load(Ordering::Acquire);
        worker.request(move || {
            let _ = held.recv();
        });

        // Well under IDLE_TICK: proves the thread is inside the work, not just slow.
        std::thread::sleep(Duration::from_millis(200));
        assert_eq!(
            TICKS.load(Ordering::Acquire),
            at_start,
            "nothing is looked at between a request being taken up and the work being done"
        );

        let _ = holding.send(());
    }

    /// Idle-hook invocation counter for the test above; the hook is a plain `fn`, so state is
    /// static.
    static TICKS: AtomicUsize = AtomicUsize::new(0);

    fn tick() -> Option<Duration> {
        TICKS.fetch_add(1, Ordering::AcqRel);
        Some(IDLE_TICK)
    }

    /// Ceiling for "a waiting request is taken up without waiting out `IDLE_TICK`": 300 ms.
    /// UNIT: milliseconds (300).
    const ANSWERED: Duration = Duration::from_millis(300);

    /// Worker whose idle hook is `put_down_the_first_time`; set once by the gap test.
    static IDLED_FOR: OnceLock<&'static Worker> = OnceLock::new();

    /// Invocation count of `put_down_the_first_time`; only the first call puts work down (a hook
    /// that requested every time would leave no idle gap to measure).
    static IDLES: AtomicUsize = AtomicUsize::new(0);

    /// Names reported by completed works; a `Vec` because the first work is queued by a plain
    /// `fn`, which cannot capture a channel sender.
    static REPORTED: Mutex<Vec<&'static str>> = Mutex::new(Vec::new());

    /// Idle hook that requests work on its first call only, from inside `Worker::next`'s gap
    /// between `take()` and `wait` (where the notify cannot wake a not-yet-waiting thread).
    /// CONTRACT: returns `Some(IDLE_TICK)` on every call.
    fn put_down_the_first_time() -> Option<Duration> {
        if IDLES.fetch_add(1, Ordering::AcqRel) != 0 {
            return Some(IDLE_TICK);
        }

        if let Some(worker) = IDLED_FOR.get() {
            worker.request(|| report("in the gap"));
        }

        Some(IDLE_TICK)
    }

    /// A request put down inside the idle-hook gap (lost condvar notify) is still taken up within
    /// `ANSWERED`, not after `IDLE_TICK`; afterwards the worker still waits on the slot rather
    /// than spinning (`IDLES` grows by at most 1 in `ANSWERED`).
    /// WHY deterministic: `on_idle` always runs in the gap, so the lost-notify path is not raced.
    #[test]
    fn takes_a_request_put_down_before_it_is_waiting_without_waiting_out_the_tick() {
        let worker: &'static Worker =
            Box::leak(Box::new(Worker::new(Some(put_down_the_first_time))));
        assert!(
            IDLED_FOR.set(worker).is_ok(),
            "the hook is put into one worker of a test's own, as every other worker here is"
        );
        worker.wake();

        assert_ran_within(ANSWERED, "in the gap");

        worker.request(|| report("after the gap"));
        assert_ran_within(ANSWERED, "after the gap");

        // Still a wait, not a spin: at most one idle-hook call per tick.
        let idles = IDLES.load(Ordering::Acquire);
        std::thread::sleep(ANSWERED);
        assert!(
            IDLES.load(Ordering::Acquire) <= idles + 1,
            "a slot with nothing in it is waited on rather than looked at again and again"
        );
    }

    /// Record that a work ran.
    fn report(name: &'static str) {
        REPORTED
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .push(name);
    }

    /// Assert `name` was reported within `ceiling`; waits up to `ceiling + IDLE_TICK` so a failure
    /// reports the real time taken instead of the ceiling.
    fn assert_ran_within(ceiling: Duration, name: &str) {
        let start = Instant::now();
        let watched = ceiling + IDLE_TICK;

        while !reported(name) && start.elapsed() < watched {
            std::thread::sleep(Duration::from_millis(5));
        }

        let took = start.elapsed();
        assert!(
            took < ceiling && reported(name),
            "{name:?} is taken up rather than left for the {IDLE_TICK:?} tick to run out, and \
             took {took:?} of the {ceiling:?} it was given"
        );
    }

    fn reported(name: &str) -> bool {
        REPORTED
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .contains(&name)
    }

    /// In-flight record contract: `begin` publishes `source` for that adapter only; a fresh run is
    /// not `hung`; `stop` clears it so `hung` is `None` even with `Duration::ZERO`.
    /// Holds `IN_FLIGHT_TAKEN` (shared table).
    #[test]
    fn a_run_is_said_to_be_what_it_is_and_forgotten_when_it_stops() {
        let _in_flight = IN_FLIGHT_TAKEN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let source = PathBuf::from("book.epub");
        let pid = std::process::id();

        assert!(
            running_source(Adapter::Calibre).is_none(),
            "nothing is running before anything has been begun"
        );

        begin(Adapter::Calibre, &source, pid);
        assert_eq!(
            running_source(Adapter::Calibre).as_deref(),
            Some(source.as_path()),
            "what is running is the file it was begun for"
        );
        assert!(
            hung(Adapter::Calibre, Duration::from_secs(30)).is_none(),
            "a run that has just begun is a file being read and is left to it"
        );
        assert!(
            running_source(Adapter::ImageMagick).is_none(),
            "and it is not another adapter's run"
        );

        stop(Adapter::Calibre);
        assert!(
            running_source(Adapter::Calibre).is_none(),
            "a run that has stopped is not one that is still going"
        );
        assert!(
            hung(Adapter::Calibre, Duration::ZERO).is_none(),
            "and there is nothing to end, however long a bound it is given"
        );
    }

    /// The table is keyed by `Adapter`: two adapters' runs coexist; `stop` of one leaves the
    /// other's untouched. Holds `IN_FLIGHT_TAKEN`.
    #[test]
    fn one_adapters_run_is_not_anothers() {
        let _in_flight = IN_FLIGHT_TAKEN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        begin(Adapter::PeaZip, Path::new("backup.cab"), std::process::id());
        begin(
            Adapter::ImageMagick,
            Path::new("shot.nef"),
            std::process::id(),
        );

        assert_eq!(
            running_source(Adapter::PeaZip).as_deref(),
            Some(Path::new("backup.cab"))
        );
        assert_eq!(
            running_source(Adapter::ImageMagick).as_deref(),
            Some(Path::new("shot.nef")),
            "each adapter is told about its own run and no other"
        );
        assert!(
            running_source(Adapter::LibreOffice).is_none(),
            "and an adapter with nothing running is told so"
        );

        stop(Adapter::PeaZip);
        assert!(
            running_source(Adapter::ImageMagick).is_some(),
            "ending one adapter's run leaves the other's alone"
        );

        stop(Adapter::ImageMagick);
    }

    /// `outran` boundary: `elapsed >= give_up` is hung; just under (`give_up - 1 s`) is not.
    #[test]
    fn a_run_is_hung_only_once_it_has_outrun_the_give_up() {
        let began = Duration::from_secs(60);
        let give_up = Duration::from_secs(30);

        assert!(!outran(Instant::now(), give_up));
        assert!(!outran(
            Instant::now() - (give_up - Duration::from_secs(1)),
            give_up
        ));
        assert!(outran(Instant::now() - give_up, give_up));
        assert!(outran(
            Instant::now() - (give_up + Duration::from_secs(30)),
            give_up
        ));
        assert!(outran(Instant::now() - began, give_up));
    }

    /// `end_hung` end-to-end with a recorded `ping.exe` stand-in (`STAND_IN`, `IN_FLIGHT_TAKEN`):
    /// `Duration::from_secs(30)` leaves a just-begun run alive; `Duration::ZERO` ends it via
    /// `terminate_owned` (re-verified by recorded image + start time).
    #[test]
    fn a_run_that_has_outran_its_give_up_is_ended_and_one_that_has_not_is_not() {
        let _stand_in = engine_processes::STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let _in_flight = IN_FLIGHT_TAKEN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let mut engine = crate::app::engine_processes::hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a process to stand in for the engine");
        let pid = engine.id();

        assert!(
            engine_processes::processes_named("ping.exe").contains(&pid),
            "the stand-in runs the image the record below names it by"
        );
        engine_processes::record("ping.exe", pid);

        begin(Adapter::LibreOffice, Path::new("drawing.cdr"), pid);
        end_hung(Adapter::LibreOffice, Duration::from_secs(30));
        assert!(
            engine_processes::is_running(pid),
            "a run that has just begun is a file being read, and is left to it"
        );

        // Duration::ZERO makes the run outrun immediately: same decision without a 30 s wait.
        end_hung(Adapter::LibreOffice, Duration::ZERO);
        assert!(
            !engine_processes::is_running(pid),
            "the engine a run has outrun is ended"
        );

        stop(Adapter::LibreOffice);
        let _ = engine.wait();
    }

    /// `end_hung` end-to-end with an adopt-only `ping.exe` stand-in: `imagemagick_render` and
    /// `peazip_render` call `adopt` but never `record`, so `terminate_owned` has no record for
    /// them. `begin` captures the child's image + start time, and `end_hung` ends it through
    /// `terminate_verified` with that identity once the run outruns the bound; a fresh run stays
    /// alive. Holds `STAND_IN` and `IN_FLIGHT_TAKEN` (process-wide test locks).
    #[test]
    fn an_adopted_run_without_a_record_is_ended_once_it_has_outrun_its_give_up() {
        let _stand_in = engine_processes::STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let _in_flight = IN_FLIGHT_TAKEN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let mut engine = crate::app::engine_processes::hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a process to stand in for the engine");
        let pid = engine.id();

        // Stands in for the adopt-only children of `imagemagick_render`/`peazip_render`: in the
        // job object, deliberately without a `record` for `terminate_owned` to re-verify.
        engine_processes::adopt(pid);
        assert!(
            engine_processes::recorded_created(pid).is_none(),
            "the stand-in has no record, as an adopt-only engine child has none"
        );

        begin(Adapter::ImageMagick, Path::new("shot.nef"), pid);
        end_hung(Adapter::ImageMagick, Duration::from_secs(30));
        assert!(
            engine_processes::is_running(pid),
            "a run that has just begun is a conversion being drawn, and is left to it"
        );

        end_hung(Adapter::ImageMagick, Duration::ZERO);
        assert!(
            !engine_processes::is_running(pid),
            "an adopt-only child that has outrun its bound is ended by its captured identity"
        );

        stop(Adapter::ImageMagick);
        let _ = engine.wait();
    }

    /// `wait` contract: a child exiting inside the bound returns `Some(success status)`; one that
    /// outlasts its bound returns `None` after ending descendants and killing it, well before the
    /// process would have exited on its own. Holds `STAND_IN` (`ping.exe` stand-in).
    #[test]
    fn ends_a_run_rather_than_waiting_past_its_bound() {
        let _stand_in = engine_processes::STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let give_up = Duration::from_secs(30);
        let poll = Duration::from_millis(50);

        let mut quick = crate::app::engine_processes::hidden_command("ping")
            .args(["-n", "1", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a process that ends on its own");
        let status = wait(&mut quick, give_up, poll).expect("a status");
        assert!(
            status.success(),
            "a run that finishes inside its bound is answered as it always was"
        );

        let mut engine = crate::app::engine_processes::hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a process to stand in for the engine");
        let pid = engine.id();
        let started = Instant::now();

        assert!(
            wait(&mut engine, Duration::from_millis(300), poll).is_none(),
            "a run that has outrun its bound is ended, not waited on"
        );
        assert!(
            started.elapsed() < Duration::from_secs(5),
            "and the wait ends at the bound it was given rather than when the process would have"
        );
        assert!(
            !engine_processes::is_running(pid),
            "the engine is gone with it"
        );
        let _ = engine.wait();
    }

    #[test]
    fn read_stdout_within_budget_accepts_exact_and_rejects_overflow() {
        let exact = vec![b'a'; 8];
        assert_eq!(
            read_stdout_within_budget(std::io::Cursor::new(&exact), 8),
            Some(exact)
        );

        let over = vec![b'a'; 9];
        assert_eq!(
            read_stdout_within_budget(std::io::Cursor::new(&over), 8),
            None,
            "budget + 1 must fail explicitly instead of silently truncating"
        );
    }

    #[test]
    fn read_file_within_budget_and_temp_file_guard_cleanup_on_early_return() {
        let dir = std::env::temp_dir().join("rhp-supervisor-guard-tests");
        let _ = std::fs::create_dir_all(&dir);
        let ok_path = dir.join("ok.bin");
        let over_path = dir.join("over.bin");
        let guarded_path = dir.join("guarded.bin");

        std::fs::write(&ok_path, [1u8, 2, 3, 4]).expect("write ok");
        std::fs::write(&over_path, [1u8, 2, 3, 4, 5]).expect("write over");
        std::fs::write(&guarded_path, b"not-a-pdf").expect("write guarded");

        assert_eq!(read_file_within_budget(&ok_path, 4), Some(vec![1, 2, 3, 4]));
        assert_eq!(read_file_within_budget(&over_path, 4), None);

        let early_return = || -> Option<Vec<u8>> {
            let guard = TempFileGuard::new(guarded_path.clone());
            let bytes = read_file_within_budget(guard.path(), 64)?;
            if !bytes.starts_with(b"%PDF-") {
                return None;
            }
            Some(bytes)
        };
        assert!(early_return().is_none());
        assert!(
            !guarded_path.exists(),
            "TempFileGuard must remove staged file on early return"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn temp_dir_guard_removes_a_stage_directory_on_drop() {
        let dir = std::env::temp_dir().join("rhp-supervisor-dir-guard-test");
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(dir.join("nested")).expect("a stage directory");
        std::fs::write(dir.join("nested").join("page.pdf"), b"%PDF-1.7").expect("a written page");

        let early_return = || -> Option<()> {
            let _guard = TempDirGuard::new(dir.clone());
            assert!(dir.is_dir());
            None
        };

        assert!(early_return().is_none());
        assert!(!dir.exists(), "the stage directory is removed on drop");
    }
}
