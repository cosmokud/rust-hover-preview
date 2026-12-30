use crate::app::engine_processes;
use crate::config::config::EngineIdle;
use crate::formats::office_formats::OfficeApp;
use crate::CONFIG;
use once_cell::sync::Lazy;
use std::path::Path;
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

use windows::core::VARIANT;
use windows::Win32::Foundation::{BOOL, HWND, LPARAM};
use windows::Win32::UI::Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetWindowThreadProcessId, IsWindowVisible, ShowWindow,
    EVENT_OBJECT_SHOW, SW_HIDE, WINEVENT_OUTOFCONTEXT,
};

use super::com::Object;
use super::renderers::{
    alerts_off, render_excel, render_excel_whole, render_powerpoint, render_powerpoint_whole,
    render_word, render_word_whole, RenderTarget,
};
use super::worker::{pump_messages, wait_for_message};

/// Office engine TTL setting: `AppConfig::office_engine_idle` (tray `Engine → Office Engine TTL`),
/// shared with the LibreOffice kept-engine thread (`src/engines/libreoffice_render.rs::kept_idle`).
///
/// Read live under `CONFIG`, never captured, so a changed setting applies to warm engines: the
/// worker re-reads it on every pass, and `apply_config_reload_diff` in
/// `src/ui/preview_window/event_loop.rs` calls `office_render::wake` after a config reload.
/// Fallback on lock poison: `EngineIdle::Away`.
fn engine_idle() -> EngineIdle {
    CONFIG
        .lock()
        .map(|config| config.office_engine_idle)
        .unwrap_or(EngineIdle::Away)
}

/// `msoAutomationSecurityForceDisable` = 3: switch macro execution off entirely.
const MSO_AUTOMATION_SECURITY_FORCE_DISABLE: i32 = 3;

/// Window class of Office's export progress bar ("Publishing…" on the desktop).
///
/// WHY class, not title: the title is localized; the class is constant. See [`ProgressWindowHider`].
const MSO_PROGRESS_WINDOW_CLASS: &str = "CMsoProgressBarWindow";
/// Progress-hider queue wait between checks of the stop flag; UNIT: ms. The WinEvent hook wakes
/// `wait_for_message` when the bar is shown; this timeout only bounds noticing that the render ended.
const PROGRESS_WAIT_MS: u32 = 5;
/// Interval between `EnumWindows` sweeps of the watched process; UNIT: duration (100 ms). The
/// event hook catches the bar the moment it appears; the sweep is the fallback if no event arrives.
const PROGRESS_SWEEP_INTERVAL: Duration = Duration::from_millis(100);
/// Buffer capacity (UTF-16 code units) passed to `GetClassNameW`.
const MAX_CLASS_NAME: usize = 256;

// ------------------------------------------------------------------ engines

/// One Office automation instance plus what is needed to leave the user's instance as found.
pub(super) struct Engine {
    /// Office family this instance serves; selects the renderer and image name.
    app_kind: OfficeApp,
    /// Late-bound `IDispatch` wrapper (see `src/engines/office_render/com.rs::Object`).
    app: Object,
    /// CONTRACT: `true` when activation attached to an instance already running for the user.
    /// An attached instance is never hidden, quit, or ended; render settings are still restored.
    pub(super) attached: bool,
    /// Processes this app started for this instance and recorded in `engine_processes`.
    /// Ended via `terminate_owned` only when the engine is abandoned or does not exit after `Quit`.
    /// Empty while an owned activation's process is still starting (`pending_id` watches it).
    pub(super) owned_pids: Vec<u32>,
    /// `PendingActivation` record id watching this engine's still-starting process.
    pending_id: Option<u64>,
    /// Pre-activation timestamp a late process must start at/after; UNIT: FILETIME ticks (100 ns).
    pending_cutoff: Option<u64>,
    /// When this engine last drew a page (set at creation and by `worker.rs` after each render).
    /// Each family's engine runs on its own clock, so the most recently used family outlives others.
    pub(super) idle_since: Instant,
    /// Whether render settings are currently applied and await `restore_settings`; `false` while
    /// the engine sits warm/idle between documents.
    settings_taken: bool,
    /// `DisplayAlerts`/`AutomationSecurity` values read from the instance before the current render,
    /// held for `restore_settings` (read fresh per render, never cached from creation).
    previous_alerts: Option<VARIANT>,
    previous_security: Option<VARIANT>,
    /// Set by `abandon`: the engine refused a page (lost automation state), so `Drop` ends its owned
    /// processes with `terminate_owned` instead of calling `Quit` (which could hang).
    abandoned: bool,
}

/// Whether an engine of `app_kind` may be let go: `afk::engine_is_idle(idle, idle_for)` plus, for
/// `EngineIdle::Away` only, no local preview of this family on screen.
///
/// `Seconds(n)` expires at `idle_for >= n`; `Indefinite` never; `Away` expires when the run is away
/// (`src/app/afk.rs::the_run_is_away`) or `idle_for >= afk_timer_seconds`, but spares the family
/// the local hover/pin is showing while it stays up. An unused sibling family is still let go.
pub(super) fn the_engine_is_idle(
    idle: EngineIdle,
    app_kind: OfficeApp,
    idle_for: Duration,
) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
        && !(idle == EngineIdle::Away && a_local_preview_shows_family(app_kind))
}

/// UNIT: duration (500 ms) that `harvest_new_processes` keeps polling after `Object::create`
/// returns, because COM activation can return before the application process appears in a snapshot.
const OWNED_PID_HARVEST_WINDOW: Duration = Duration::from_millis(500);
/// UNIT: ms message-queue wait between harvest polls; the worker pumps messages each round so the
/// apartment-threaded server is not blocked while it looks.
const OWNED_PID_HARVEST_POLL_MS: u32 = 25;

/// Tolerance between a process start time and the pre-activation cutoff; UNIT: FILETIME ticks
/// (100 ns), 20_000_000 = 2 s. Both come from the system clock; the tolerance absorbs rounding
/// and snapshot delay at the boundary. A process with `created == 0` (unreadable) never counts as
/// new (`is_new_since`).
const OWNERSHIP_SKEW_TICKS: u64 = 20_000_000;

/// UNIT: duration (10 s) an abandoned activation record stays after abandonment so a late-starting
/// Office process can still be swept (`PendingActivation::remove_at`).
const PENDING_ACTIVATION_GRACE: Duration = Duration::from_secs(10);
/// UNIT: ms sleep between sweeps in `pending_sweeper_main` (200 ms).
const PENDING_SWEEP_INTERVAL: Duration = Duration::from_millis(200);
/// Maximum time after its activation (`cutoff`) a late Office process may still be attributed to
/// it; UNIT: FILETIME ticks (100 ns), 150_000_000 = 15 s. Bounds the sweep so an old abandoned
/// activation cannot claim processes started by a later one.
const ACTIVATION_SPAWN_WINDOW_TICKS: u64 = 150_000_000; // 15 seconds

/// Latest creation tick attributed to an abandoned activation: `min(now, cutoff + 15 s)`. Processes
/// created after this belong to a later activation (`sweep_pending_activations` skips them).
fn activation_sweep_upper_bound(cutoff: u64, now: u64) -> u64 {
    now.min(cutoff.saturating_add(ACTIVATION_SPAWN_WINDOW_TICKS))
}

/// Process snapshot data used to classify ownership of an activation.
/// UNIT: `created` = FILETIME ticks (100 ns); `parent_image` = parent image name, `None` when the
/// parent pid is absent from the snapshot.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct Candidate {
    pub(super) pid: u32,
    pub(super) created: u64,
    pub(super) parent_image: Option<String>,
}

/// What an activation's processes came to.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) enum Ownership {
    /// The user's own instance was already running and nothing new appeared: activation
    /// attached to it.
    Attached,
    /// These processes are this app's own. Empty means the instance is ours but its
    /// process has not appeared yet (or was abandoned before it did): never attached.
    Owned(Vec<u32>),
}

/// Whether `created` (FILETIME ticks) is at/after `cutoff` within `OWNERSHIP_SKEW_TICKS`;
/// `created == 0` (unreadable start time) is never new.
fn is_new_since(created: u64, cutoff: u64) -> bool {
    created != 0 && created.saturating_add(OWNERSHIP_SKEW_TICKS) >= cutoff
}

/// DCOM-launched Office processes appear as children of `svchost.exe`.
fn is_automation_launched(parent_image: Option<&str>) -> bool {
    parent_image.is_some_and(|parent| parent.eq_ignore_ascii_case("svchost.exe"))
}

/// A process launched by `explorer.exe` is a concurrent user launch of Office.
fn is_explorer_launched(parent_image: Option<&str>) -> bool {
    parent_image.is_some_and(|parent| parent.eq_ignore_ascii_case("explorer.exe"))
}

/// Decide whether an activation attached to the user's instance or owns new processes.
///
/// Pure so the rule is testable without Office. Candidates are processes not in `before` and new
/// since `cutoff` (`is_new_since`). `com_pid` (window owner COM reported) is owned if not in
/// `before`, even when the harvest missed it. Otherwise preference order: automation launches
/// (`svchost.exe` parent); if none, non-Explorer fresh processes; an Explorer-parented launch while
/// `before` is non-empty is ignored as a concurrent user launch (`Attached`); with `before` empty,
/// all fresh processes are owned. An empty `before` with nothing new is `Owned(vec![])`, never
/// `Attached`: an instance absent before `CoCreateInstance` succeeded is this app's even while its
/// process has not appeared yet.
pub(super) fn classify_ownership(
    before: &[u32],
    candidates: &[Candidate],
    com_pid: Option<u32>,
    cutoff: u64,
) -> Ownership {
    let fresh: Vec<&Candidate> = candidates
        .iter()
        .filter(|candidate| {
            !before.contains(&candidate.pid) && is_new_since(candidate.created, cutoff)
        })
        .collect();

    let mut chosen: Vec<u32> = Vec::new();
    let push_unique = |chosen: &mut Vec<u32>, pid: u32| {
        if !chosen.contains(&pid) {
            chosen.push(pid);
        }
    };

    if let Some(pid) = com_pid {
        if !before.contains(&pid) {
            push_unique(&mut chosen, pid);
        }
    }

    let automation: Vec<u32> = fresh
        .iter()
        .filter(|candidate| is_automation_launched(candidate.parent_image.as_deref()))
        .map(|candidate| candidate.pid)
        .collect();
    let non_explorer: Vec<u32> = fresh
        .iter()
        .filter(|candidate| !is_explorer_launched(candidate.parent_image.as_deref()))
        .map(|candidate| candidate.pid)
        .collect();
    let all_fresh: Vec<u32> = fresh.iter().map(|candidate| candidate.pid).collect();

    let preferred = if !automation.is_empty() {
        automation
    } else if !non_explorer.is_empty() {
        non_explorer
    } else if !before.is_empty() {
        // Only an explorer-parented launch appeared while the user already had an
        // instance open: that is a concurrent user launch, not this activation.
        Vec::new()
    } else {
        all_fresh
    };
    for pid in preferred {
        push_unique(&mut chosen, pid);
    }

    if !chosen.is_empty() {
        Ownership::Owned(chosen)
    } else if before.is_empty() {
        Ownership::Owned(Vec::new())
    } else {
        Ownership::Attached
    }
}

/// Window handle exposed by an automation object: tries `Hwnd`, `HWND`, `ActiveWindow.Hwnd`, then
/// `Windows(1).Hwnd`. Non-positive or non-integer values yield `None`.
fn hwnd_from_com(app: &Object) -> Option<HWND> {
    let value = app
        .value("Hwnd")
        .or_else(|| app.value("HWND"))
        .or_else(|| {
            app.member("ActiveWindow")
                .and_then(|window| window.value("Hwnd"))
        })
        .or_else(|| {
            app.member("Windows")
                .and_then(|windows| windows.item(1))
                .and_then(|window| window.value("Hwnd"))
        })?;

    let raw = i32::try_from(&value).ok().or_else(|| {
        i64::try_from(&value)
            .ok()
            .and_then(|raw| i32::try_from(raw).ok())
    })?;
    if raw <= 0 {
        return None;
    }

    Some(HWND(raw as isize as *mut core::ffi::c_void))
}

/// Process id of the automation object's own window, when the family exposes one and the window
/// belongs to a fresh process of `app_kind`'s image: pid not in `before` and
/// `is_new_since(fact.created, cutoff)`. `resolve_pending_once` calls this with an empty `before`.
fn owned_pid_from_com(
    app: &Object,
    app_kind: OfficeApp,
    before: &[u32],
    cutoff: u64,
) -> Option<u32> {
    let hwnd = hwnd_from_com(app)?;
    let mut pid = 0u32;
    unsafe {
        GetWindowThreadProcessId(hwnd, Some(&mut pid));
    }
    if pid == 0 || before.contains(&pid) {
        return None;
    }

    engine_processes::processes_with_facts(app_kind.image_name())
        .into_iter()
        .find(|fact| fact.pid == pid && is_new_since(fact.created, cutoff))
        .map(|fact| fact.pid)
}

/// Fresh `image_name` processes not in `before` and new since `cutoff`, as ownership candidates.
fn candidates_from_facts(image_name: &str, before: &[u32], cutoff: u64) -> Vec<Candidate> {
    engine_processes::processes_with_facts(image_name)
        .into_iter()
        .filter(|fact| !before.contains(&fact.pid) && is_new_since(fact.created, cutoff))
        .map(|fact| Candidate {
            pid: fact.pid,
            created: fact.created,
            parent_image: fact.parent_image,
        })
        .collect()
}

/// Collect every new process of `image_name` appearing during `OWNED_PID_HARVEST_WINDOW`.
///
/// COM activation can return before the application's process appears in a process snapshot, so
/// polling runs for the whole window rather than stopping at the first hit; one activation may
/// start several processes. The worker pumps messages between polls so the apartment-threaded
/// server is not blocked.
fn harvest_new_processes(image_name: &str, before: &[u32], cutoff: u64) -> Vec<Candidate> {
    let deadline = Instant::now() + OWNED_PID_HARVEST_WINDOW;
    let mut found: Vec<Candidate> = Vec::new();

    loop {
        for candidate in candidates_from_facts(image_name, before, cutoff) {
            if !found.iter().any(|existing| existing.pid == candidate.pid) {
                found.push(candidate);
            }
        }
        if Instant::now() >= deadline {
            break;
        }

        pump_messages();
        wait_for_message(OWNED_PID_HARVEST_POLL_MS);
    }

    found
}

// ---------------------------------------------------- pending activations

/// An activation whose process had not appeared when the worker that asked for it was
/// abandoned (or switched off). Kept only so a late-appearing automation-launched Office
/// process can be swept without touching any process that existed before the activation.
struct PendingActivation {
    /// Record id returned by `register_pending`; held by `Engine::pending_id` until resolved.
    id: u64,
    /// Office executable name (e.g. `WINWORD.EXE`) this activation was for.
    image: &'static str,
    /// Pre-activation start-time cutoff; UNIT: FILETIME ticks (100 ns).
    cutoff: u64,
    /// Pids running before activation; never swept.
    before_pids: Vec<u32>,
    /// `None` while active; after abandonment: upper creation tick (FILETIME) still attributed to
    /// this activation (`activation_sweep_upper_bound`).
    abandoned_after: Option<u64>,
    /// Grace deadline after abandonment; `sweep_pending_activations` drops the record once passed.
    remove_at: Option<Instant>,
}

/// Next `PendingActivation::id`; unique ids only, relaxed ordering is enough.
static NEXT_PENDING_ID: AtomicU64 = AtomicU64::new(1);
/// INVARIANT: at most one `pending_sweeper_main` thread; claimed by `ensure_pending_sweeper`,
/// released/re-claimed under `PENDING_ACTIVATIONS` on exit in `pending_sweeper_main`.
static PENDING_SWEEPER_RUNNING: AtomicBool = AtomicBool::new(false);
/// All pending activations; guarded by `pending_lock` (poison recovered).
static PENDING_ACTIVATIONS: Lazy<Mutex<Vec<PendingActivation>>> =
    Lazy::new(|| Mutex::new(Vec::new()));

/// Lock `PENDING_ACTIVATIONS`, recovering a poisoned mutex (a panic elsewhere must not wedge sweeps).
fn pending_lock() -> std::sync::MutexGuard<'static, Vec<PendingActivation>> {
    PENDING_ACTIVATIONS
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

/// Record an activation before `CoCreateInstance`; returns its id for `complete_pending`/`abandon_pending`.
fn register_pending(image: &'static str, before_pids: Vec<u32>, cutoff: u64) -> u64 {
    let id = NEXT_PENDING_ID.fetch_add(1, Ordering::Relaxed);
    pending_lock().push(PendingActivation {
        id,
        image,
        cutoff,
        before_pids,
        abandoned_after: None,
        remove_at: None,
    });
    id
}

/// Remove a pending activation once its engine resolved. Returns `false` when the record is missing
/// or was already abandoned (`abandoned_after.is_some()`): the sweeper then owns late processes and
/// the caller must not adopt or hide them.
fn complete_pending(id: u64) -> bool {
    let mut pending = pending_lock();
    let Some(position) = pending.iter().position(|entry| entry.id == id) else {
        return false;
    };
    let entry = pending.remove(position);
    entry.abandoned_after.is_none()
}

/// Mark one pending activation abandoned: set its attribution upper bound and removal grace, start
/// the sweeper if needed, sweep once. No-op if the record is gone.
fn abandon_pending(id: u64) {
    {
        let mut pending = pending_lock();
        let Some(entry) = pending.iter_mut().find(|entry| entry.id == id) else {
            return;
        };
        if entry.abandoned_after.is_none() {
            let now = engine_processes::filetime_now();
            entry.abandoned_after = Some(activation_sweep_upper_bound(entry.cutoff, now));
            entry.remove_at = Some(Instant::now() + PENDING_ACTIVATION_GRACE);
        }
    }
    ensure_pending_sweeper();
    sweep_pending_activations();
}

/// Mark every active pending activation abandoned and sweep once. Called from `end_owned_office`
/// when a worker is given up on, the Office tier switches off, or the app shuts down.
fn abandon_all_pending() {
    let now = engine_processes::filetime_now();
    let mut any = false;
    {
        let mut pending = pending_lock();
        for entry in pending.iter_mut() {
            any = true;
            if entry.abandoned_after.is_none() {
                entry.abandoned_after = Some(activation_sweep_upper_bound(entry.cutoff, now));
                entry.remove_at = Some(Instant::now() + PENDING_ACTIVATION_GRACE);
            }
        }
    }
    if any {
        ensure_pending_sweeper();
        sweep_pending_activations();
    }
}

/// Start `pending_sweeper_main` unless already running (`PENDING_SWEEPER_RUNNING`).
fn ensure_pending_sweeper() {
    if PENDING_SWEEPER_RUNNING.swap(true, Ordering::AcqRel) {
        return;
    }
    std::thread::spawn(pending_sweeper_main);
}

/// Sweeper loop: sweep, then sleep `PENDING_SWEEP_INTERVAL` while any abandoned record exists.
///
/// GOTCHA: releasing `PENDING_SWEEPER_RUNNING` and re-checking/claiming it under the lock prevents
/// a lost wake when `abandon_pending` races the exit; a lost re-claim means another thread took
/// over, so this one exits.
fn pending_sweeper_main() {
    loop {
        sweep_pending_activations();
        let has_abandoned = pending_lock()
            .iter()
            .any(|entry| entry.abandoned_after.is_some());
        if !has_abandoned {
            PENDING_SWEEPER_RUNNING.store(false, Ordering::Release);
            if !pending_lock()
                .iter()
                .any(|entry| entry.abandoned_after.is_some())
            {
                return;
            }
            if PENDING_SWEEPER_RUNNING.swap(true, Ordering::AcqRel) {
                return;
            }
        }
        std::thread::sleep(PENDING_SWEEP_INTERVAL);
    }
}

/// End automation-launched Office processes attributable to abandoned activations, then drop
/// records past `remove_at`.
///
/// A process is swept only when: pid not in `before_pids`; not already recorded in
/// `engine_processes` (`recorded_created` is `None`); `is_new_since(created, cutoff)`;
/// `created <= abandoned_after` (a later process belongs to a newer activation); parent image is
/// `svchost.exe` (`is_automation_launched`). Ends via `terminate_verified(pid, image, Some(created))`.
fn sweep_pending_activations() {
    let snapshot: Vec<(&'static str, u64, Vec<u32>, u64)> = pending_lock()
        .iter()
        .filter_map(|entry| {
            entry
                .abandoned_after
                .map(|after| (entry.image, entry.cutoff, entry.before_pids.clone(), after))
        })
        .collect();

    for (image, cutoff, before_pids, abandoned_after) in snapshot {
        for fact in engine_processes::processes_with_facts(image) {
            if before_pids.contains(&fact.pid) {
                continue;
            }
            if engine_processes::recorded_created(fact.pid).is_some() {
                continue;
            }
            if !is_new_since(fact.created, cutoff) {
                continue;
            }
            // A process that began after the abandonment belongs to whatever activation
            // came next, never to the one that was given up on.
            if fact.created > abandoned_after {
                continue;
            }
            if !is_automation_launched(fact.parent_image.as_deref()) {
                continue;
            }
            engine_processes::terminate_verified(fact.pid, &fact.image, Some(fact.created));
        }
    }

    let now = Instant::now();
    pending_lock().retain(|entry| entry.remove_at.is_none_or(|remove_at| now < remove_at));
}

/// End every recorded Office automation process this app started (`engine_processes::end_recorded`),
/// wait for them to go, and sweep abandoned pending activations.
///
/// Scoped to the three Office images (`OfficeApp::image_name()`) rather than
/// `engine_processes::terminate_all_owned`: it runs when a worker is abandoned, the Office tier is
/// switched off, or shutdown finds the worker stuck, and must never end the LibreOffice engine, a
/// WebView2 browser, a converter, or a player held by the rest of the app.
/// Callers: `src/engines/office_render/worker.rs` (`shutdown`, `stop_engines`, `abandon_generation`).
pub(super) fn end_owned_office() {
    for app in [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint] {
        engine_processes::end_recorded(app.image_name());
    }
    abandon_all_pending();
}

/// Whether this process's own preview (hover or pin on this screen) shows a document of
/// `app_kind`'s family.
///
/// This process's preview only: a detached window in another process spares its own pin's engine,
/// never this process's. XREF: `src/ui/preview_window/requests.rs::a_local_preview_shows`.
fn a_local_preview_shows_family(app_kind: OfficeApp) -> bool {
    crate::ui::preview_window::a_local_preview_shows(|path| {
        crate::formats::office_formats::app_for(path) == Some(app_kind)
    })
}

impl Engine {
    pub(super) fn create(app_kind: OfficeApp) -> Option<Self> {
        let image = app_kind.image_name();

        // Snapshot the family's running pids and the pre-activation timestamp so processes this
        // activation starts can be told from the user's own — including a slow starter not yet in a
        // snapshot when `CoCreateInstance` returns.
        let cutoff = engine_processes::filetime_now();
        let before: Vec<u32> = engine_processes::processes_with_facts(image)
            .into_iter()
            .map(|fact| fact.pid)
            .collect();
        let pending_id = register_pending(image, before.clone(), cutoff);

        let Some(app) = Object::create(app_kind.prog_id()) else {
            let _ = complete_pending(pending_id);
            return None;
        };

        // Ask COM for its own window's pid first (the exact process that answered), then fall back
        // to every new process of this family over the harvest window. New-since-cutoff processes
        // not in `before` are ours; an instance absent before `CoCreateInstance` succeeded stays
        // ours even while its process is still starting.
        let com_pid = owned_pid_from_com(&app, app_kind, &before, cutoff);
        let candidates = harvest_new_processes(image, &before, cutoff);
        let ownership = classify_ownership(&before, &candidates, com_pid, cutoff);

        let keep_pending = matches!(&ownership, Ownership::Owned(pids) if pids.is_empty());
        if !keep_pending && !complete_pending(pending_id) {
            // Activation was abandoned while still starting: whatever appeared belongs to the
            // sweeper, not to this stale worker.
            return None;
        }

        let (attached, owned_pids) = match ownership {
            Ownership::Attached => (true, Vec::new()),
            Ownership::Owned(pids) => (false, pids),
        };
        for pid in &owned_pids {
            engine_processes::record(image, *pid);
        }

        // User's own instance is never hidden (that would take their windows away); an owned
        // instance is hidden here, before it can show.
        if !attached {
            let _ = app.set("Visible", VARIANT::from(false));
        }

        Some(Self {
            app_kind,
            app,
            attached,
            owned_pids,
            pending_id: keep_pending.then_some(pending_id),
            pending_cutoff: keep_pending.then_some(cutoff),
            idle_since: Instant::now(),
            settings_taken: false,
            previous_alerts: None,
            previous_security: None,
            abandoned: false,
        })
    }

    /// Resolve an owned engine whose process had not appeared at activation: ask COM for its window
    /// once more and take one process snapshot. Called at the start and end of `render` and
    /// `render_whole` and from `Drop` (non-attached), so a slow-spawning Office process is still
    /// hidden, recorded and adopted. If the activation was abandoned meanwhile, `complete_pending`
    /// returns false and the sweeper keeps ownership of late processes.
    fn resolve_pending_once(&mut self) {
        let Some(id) = self.pending_id else {
            return;
        };
        let Some(cutoff) = self.pending_cutoff else {
            return;
        };

        let com_pid = owned_pid_from_com(&self.app, self.app_kind, &[], cutoff);
        let candidates = candidates_from_facts(self.app_kind.image_name(), &[], cutoff);
        let pids = match classify_ownership(&[], &candidates, com_pid, cutoff) {
            Ownership::Owned(pids) if !pids.is_empty() => pids,
            _ => return,
        };

        if complete_pending(id) {
            for pid in &pids {
                engine_processes::record(self.app_kind.image_name(), *pid);
            }
            self.owned_pids = pids;
            let _ = self.app.set("Visible", VARIANT::from(false));
        }
        // If the activation was abandoned meanwhile, the sweeper owns whatever appears
        // late; a stale worker must not adopt it beside a newer worker's engine.
        self.pending_id = None;
        self.pending_cutoff = None;
    }

    pub(super) fn render(
        &mut self,
        source: &Path,
        target: &RenderTarget,
        width: u32,
        height: u32,
        retrying: bool,
    ) -> bool {
        self.resolve_pending_once();

        // Settings are taken per render and restored right after: a warm engine (kept an hour or
        // forever) must not hold the user's Office reconfigured while idle.
        self.take_settings();

        // The only screen-visible part of a render is Office's own progress window, and only for
        // processes this app started (`owned_pids`); see `ProgressWindowHider`.
        let _hiders: Vec<ProgressWindowHider> = self
            .owned_pids
            .iter()
            .map(|pid| ProgressWindowHider::new(*pid))
            .collect();

        let rendered = match self.app_kind {
            OfficeApp::Word => render_word(&self.app, source, target),
            OfficeApp::Excel => render_excel(&self.app, source, target, retrying),
            OfficeApp::PowerPoint => render_powerpoint(&self.app, source, target, width, height),
        };

        // A slow activation may only have appeared while the render was underway.
        self.resolve_pending_once();
        self.restore_settings();
        rendered
    }

    /// Export the whole document as one PDF for a pin's Full Mode viewer: same settings and
    /// progress-window hygiene as `render`, over `renderers::render_*_whole` (all pages/slides/sheets
    /// rather than the first page). Caller: `src/engines/office_render/worker.rs::render_whole_request`.
    pub(super) fn render_whole(&mut self, source: &Path, target: &RenderTarget) -> bool {
        self.resolve_pending_once();
        self.take_settings();

        let _hiders: Vec<ProgressWindowHider> = self
            .owned_pids
            .iter()
            .map(|pid| ProgressWindowHider::new(*pid))
            .collect();

        let rendered = match self.app_kind {
            OfficeApp::Word => render_word_whole(&self.app, source, target),
            OfficeApp::Excel => render_excel_whole(&self.app, source, target),
            OfficeApp::PowerPoint => render_powerpoint_whole(&self.app, source, target),
        };

        self.resolve_pending_once();
        self.restore_settings();
        rendered
    }

    /// Suppress dialogs and disable macros for the coming render, saving the instance's current
    /// `DisplayAlerts` and `AutomationSecurity` for `restore_settings`.
    ///
    /// WHY read per render, not once at creation: the instance may be the user's own Word/Excel whose
    /// settings changed since; restoring must put back what the instance says now. Sets
    /// `AutomationSecurity` to `MSO_AUTOMATION_SECURITY_FORCE_DISABLE` and `DisplayAlerts` via
    /// `renderers::alerts_off`; setter errors are ignored (property may be absent).
    fn take_settings(&mut self) {
        if self.settings_taken {
            return;
        }

        self.previous_alerts = self.app.value("DisplayAlerts");
        self.previous_security = self.app.value("AutomationSecurity");

        let _ = self.app.set(
            "AutomationSecurity",
            VARIANT::from(MSO_AUTOMATION_SECURITY_FORCE_DISABLE),
        );
        let _ = self.app.set("DisplayAlerts", alerts_off(self.app_kind));

        self.settings_taken = true;
    }

    /// Put back the `DisplayAlerts` and `AutomationSecurity` values saved by `take_settings` and
    /// clear `settings_taken`, leaving the process warm. No-op when `settings_taken` is false.
    /// Settings belong to a render, not to a process: an idle engine must not hold another app's
    /// dialogs off or macros disabled.
    fn restore_settings(&mut self) {
        if !self.settings_taken {
            return;
        }

        if let Some(alerts) = self.previous_alerts.take() {
            let _ = self.app.set("DisplayAlerts", alerts);
        }
        if let Some(security) = self.previous_security.take() {
            let _ = self.app.set("AutomationSecurity", security);
        }
        self.settings_taken = false;
    }

    /// Whether this engine has been kept as long as the Office TTL setting allows
    /// (`the_engine_is_idle(engine_idle(), app_kind, idle_since.elapsed())`).
    ///
    /// `Away` expires when the run is away (`afk::the_run_is_away`) OR this engine's idle reaches
    /// `afk_timer_seconds`, and spares the family a local preview is showing; `Seconds(n)` expires
    /// after n seconds idle; `Indefinite` never expires.
    ///
    /// Only the COM engine is dropped; rendered pages live in `src/engines/document_cache.rs`
    /// (stored by `worker.rs`), so a preview on screen stays while its engine goes.
    fn is_idle(&self) -> bool {
        the_engine_is_idle(engine_idle(), self.app_kind, self.idle_since.elapsed())
    }

    /// Mark the engine as refused-a-page and let `Drop` end it: an instance that lost its automation
    /// state answers refusals, and `Quit` would be another call into it that can hang the worker.
    /// Owned processes are ended via `engine_processes::terminate_owned`; an attached user instance
    /// is still only restored (`Drop` checks `attached` first).
    pub(super) fn abandon(mut self) {
        self.abandoned = true;
    }
}

impl Drop for Engine {
    fn drop(&mut self) {
        if !self.attached {
            self.resolve_pending_once();
        }
        if let Some(id) = self.pending_id.take() {
            // The process never showed while this engine lived: keep the activation watched so a
            // late-appearing process is still swept.
            abandon_pending(id);
        }

        // User's own instance: restore any render settings and leave it exactly as found — never
        // hidden, quit, or ended.
        if self.attached {
            self.restore_settings();
            return;
        }

        // Refused engine: end every recorded process in place. No `Quit` (another call it may not
        // answer); nothing to restore in a process about to go.
        if self.abandoned {
            for pid in &self.owned_pids {
                engine_processes::terminate_owned(*pid);
            }
            return;
        }

        // GOTCHA: keep DisplayAlerts suppressed across `Quit`; restoring alerts first lets Word pop
        // a Save/Recovery dialog and `Quit` waits on it forever. Nothing is restored in a process
        // about to go.
        let _ = self.app.set("DisplayAlerts", alerts_off(self.app_kind));
        self.settings_taken = false;
        self.previous_alerts = None;
        self.previous_security = None;

        let _ = self.app.call("Quit", &[]);

        for pid in self.owned_pids.clone() {
            let created = engine_processes::recorded_created(pid).filter(|&created| created != 0);
            // An Office app finishes quitting only while its automation client pumps messages; a
            // `Quit` that is not pumped can leave the process forever (seen with Excel). Pump for up
            // to 2 s (`wait_for_exit`); a process still alive after that is ended via
            // `terminate_owned`, which verifies image and recorded start time before terminating.
            if wait_for_exit(pid, created) {
                engine_processes::forget(pid);
            } else {
                // Still alive after `Quit`: end it. If it outlasts termination too, its
                // `engine_processes` record stays until something observes it gone; while recorded,
                // `worker.rs` refuses to start a second engine of this family beside it.
                engine_processes::terminate_owned(pid);
            }
        }
    }
}

/// The tier's held engines: one slot per Office family.
///
/// WHY per-family: Word cannot open a workbook and Excel cannot open a deck, so a single slot cost
/// an Office start every time the pointer crossed between families (with the previous family quit
/// on the way out). At most three (one per `OfficeApp` variant), created only for families actually
/// asked for pages, each reaped on its own `idle_since` clock so the most recently used family
/// outlives the rest.
pub(super) struct Engines {
    word: Option<Engine>,
    excel: Option<Engine>,
    powerpoint: Option<Engine>,
}

impl Engines {
    pub(super) fn new() -> Self {
        Self {
            word: None,
            excel: None,
            powerpoint: None,
        }
    }

    pub(super) fn slot(&mut self, app_kind: OfficeApp) -> &mut Option<Engine> {
        match app_kind {
            OfficeApp::Word => &mut self.word,
            OfficeApp::Excel => &mut self.excel,
            OfficeApp::PowerPoint => &mut self.powerpoint,
        }
    }

    pub(super) fn get(&self, app_kind: OfficeApp) -> Option<&Engine> {
        match app_kind {
            OfficeApp::Word => self.word.as_ref(),
            OfficeApp::Excel => self.excel.as_ref(),
            OfficeApp::PowerPoint => self.powerpoint.as_ref(),
        }
    }

    /// The three slots, for sweeps that act on every engine rather than one family's.
    fn all_mut(&mut self) -> [&mut Option<Engine>; 3] {
        [&mut self.word, &mut self.excel, &mut self.powerpoint]
    }

    pub(super) fn iter(&self) -> impl Iterator<Item = &Engine> {
        [&self.word, &self.excel, &self.powerpoint]
            .into_iter()
            .flatten()
    }

    /// Whether any held engine is due to be let go (`Engine::is_idle`).
    pub(super) fn has_idle(&self) -> bool {
        self.iter().any(Engine::is_idle)
    }

    /// Time until the next held engine may be let go, or `None` when nothing is owed: no engine
    /// held, every engine `Indefinite`, or only `Away` families spared because a local preview shows
    /// them (`src/ui/preview_window/requests.rs` wakes the worker when the preview changes).
    ///
    /// `Seconds(n)` -> `idle_since + n`. `Away` -> earlier of `until_away()` (`now + left`, absent
    /// when no activity has been recorded yet) and the per-engine cap `idle_since +
    /// afk::timer_duration()`. Saturates at zero. Caller: `worker.rs::wait_for_the_next_idle_expiry`.
    pub(super) fn next_idle_in(&self) -> Option<Duration> {
        let idle = engine_idle();
        let now = Instant::now();
        let mut next: Option<Instant> = None;

        for engine in self.iter() {
            let deadline = match idle {
                EngineIdle::Indefinite => None,
                EngineIdle::Seconds(seconds) => {
                    Some(engine.idle_since + Duration::from_secs(seconds))
                }
                EngineIdle::Away => {
                    if a_local_preview_shows_family(engine.app_kind) {
                        None
                    } else {
                        let timer = crate::app::afk::timer_duration();
                        let cap = engine.idle_since + timer;
                        let away = crate::app::afk::until_away().map(|left| now + left);
                        Some(away.map_or(cap, |away| away.min(cap)))
                    }
                }
            };

            if let Some(deadline) = deadline {
                next = Some(next.map_or(deadline, |next| next.min(deadline)));
            }
        }

        next.map(|deadline| deadline.saturating_duration_since(now))
    }

    /// Drop every engine due to be let go (`Engine::is_idle`). Each `Drop` calls COM (`Quit`), so
    /// `worker.rs` wraps this in the work marker (`begin_work`/`end_work`) for the stuck watchdog.
    pub(super) fn drop_idle(&mut self) {
        for engine in self.all_mut() {
            if engine.as_ref().is_some_and(Engine::is_idle) {
                *engine = None;
            }
        }
    }

    pub(super) fn is_empty(&self) -> bool {
        self.iter().next().is_none()
    }

    /// Drop every held engine; the worker calls this as it ends or when the Office tier is switched
    /// off (the thread owns the engines, so they go with it).
    pub(super) fn drop_all(&mut self) {
        for engine in self.all_mut() {
            *engine = None;
        }
    }

    /// Drop every engine an abandoned worker owns, each with `abandon()` set: owned processes are
    /// ended without calling COM `Quit` on a dead object, and without touching the current worker's
    /// state. Caller: `worker.rs` exit path when `!is_current_worker(generation)`.
    pub(super) fn abandon_and_drop_all(&mut self) {
        for engine in self.all_mut() {
            if let Some(engine) = engine.take() {
                engine.abandon();
            }
        }
    }
}

/// Pump messages for up to 2 s while `pid` exits; `true` once the process is gone.
///
/// Pumps with `wait_for_message(50)` because Office finishes quitting while its automation client
/// pumps messages. `created` is the recorded start time (`None` when unknown/0, matching by pid
/// only via `is_running_match`); a nonzero value verifies creation time, so a reused pid does not
/// hold the wait open.
pub(super) fn wait_for_exit(pid: u32, created: Option<u64>) -> bool {
    let deadline = Instant::now() + Duration::from_secs(2);

    while Instant::now() < deadline {
        if !engine_processes::is_running_match(pid, created) {
            return true;
        }
        wait_for_message(50);
    }

    !engine_processes::is_running_match(pid, created)
}

/// Hides Office's export progress window (`MSO_PROGRESS_WINDOW_CLASS`, "Publishing…") for the
/// lifetime of a render.
///
/// WHY: exporting shows this wide, short progress bar on the desktop even when the Office app is
/// invisible, and DisplayAlerts/ScreenUpdating/AutomationSecurity do not suppress it (measured);
/// hiding it is safe because the export does not depend on it being seen. Constructed only for
/// `owned_pids`, so a user's own Office keeps every window (as it keeps its dialogs and macros).
struct ProgressWindowHider {
    /// Set true by `Drop`; the watcher thread exits after its current `PROGRESS_WAIT_MS` wait.
    stop: Arc<AtomicBool>,
    /// Watcher thread; `Drop` joins it so the hook is unhooked before the render returns.
    thread: Option<std::thread::JoinHandle<()>>,
}

impl ProgressWindowHider {
    fn new(pid: u32) -> Self {
        let stop = Arc::new(AtomicBool::new(false));
        let watching = Arc::clone(&stop);
        let thread = std::thread::spawn(move || {
            unsafe {
                // GOTCHA: catch the bar the instant it is shown (WinEvent hook, out-of-context ->
                // delivered through this thread's queue); an EnumWindows sweep alone is too slow
                // (the bar was visible for a frame before the sweep). The periodic sweep stays as
                // the fallback if an event never arrives.
                let hook = SetWinEventHook(
                    EVENT_OBJECT_SHOW,
                    EVENT_OBJECT_SHOW,
                    None,
                    Some(progress_window_shown),
                    pid,
                    0,
                    WINEVENT_OUTOFCONTEXT,
                );

                let mut swept = Instant::now();
                while !watching.load(Ordering::Acquire) {
                    // ORDER: pump messages so the out-of-context hook callback runs at all; this
                    // thread owns no windows, so pumping dispatches only the hook's messages. Sweep
                    // every PROGRESS_SWEEP_INTERVAL, wait up to PROGRESS_WAIT_MS, re-check `stop`.
                    pump_messages();
                    if swept.elapsed() >= PROGRESS_SWEEP_INTERVAL {
                        swept = Instant::now();
                        let _ = EnumWindows(Some(hide_progress_window), LPARAM(pid as isize));
                    }
                    wait_for_message(PROGRESS_WAIT_MS);
                }

                if !hook.0.is_null() {
                    let _ = UnhookWinEvent(hook);
                }
            }
        });

        Self {
            stop,
            thread: Some(thread),
        }
    }
}

impl Drop for ProgressWindowHider {
    fn drop(&mut self) {
        // ORDER: set stop, then join; the join waits at most one wait+sweep interval and ensures
        // `UnhookWinEvent` ran before the render returns.
        self.stop.store(true, Ordering::Release);
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}

/// WinEvent callback (`EVENT_OBJECT_SHOW`) scoped by `SetWinEventHook` to the watched pid's
/// windows; only a window being shown is reported.
unsafe extern "system" fn progress_window_shown(
    _hook: HWINEVENTHOOK,
    _event: u32,
    window: HWND,
    object: i32,
    child: i32,
    _thread: u32,
    _time: u32,
) {
    // `OBJID_WINDOW` (0) and `CHILDID_SELF` (0): the window itself, not an accessibility child.
    if object != 0 || child != 0 {
        return;
    }

    hide_when_progress_bar(window);
}

/// `EnumWindows` callback: hide `window` when its owner pid equals `pid` and it is the progress
/// bar; always returns `BOOL(1)` so the walk continues regardless.
unsafe extern "system" fn hide_progress_window(window: HWND, pid: LPARAM) -> BOOL {
    let mut owner = 0u32;
    GetWindowThreadProcessId(window, Some(&mut owner));
    if owner == pid.0 as u32 {
        hide_when_progress_bar(window);
    }

    BOOL(1)
}

/// Hide `window` (`SW_HIDE`) when it is visible and its class equals `MSO_PROGRESS_WINDOW_CLASS`;
/// every other window is left untouched.
unsafe fn hide_when_progress_bar(window: HWND) {
    if !IsWindowVisible(window).as_bool() {
        return;
    }

    let mut class = [0u16; MAX_CLASS_NAME];
    let length = GetClassNameW(window, &mut class);
    if length > 0
        && String::from_utf16_lossy(&class[..length as usize]) == MSO_PROGRESS_WINDOW_CLASS
    {
        let _ = ShowWindow(window, SW_HIDE);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn candidate(pid: u32, created: u64, parent: Option<&str>) -> Candidate {
        Candidate {
            pid,
            created,
            parent_image: parent.map(str::to_string),
        }
    }

    #[test]
    fn an_empty_before_and_empty_harvest_is_owned_not_attached() {
        assert_eq!(
            classify_ownership(&[], &[], None, 1_000),
            Ownership::Owned(Vec::new()),
            "an instance that did not exist before activation is ours while it starts"
        );
    }

    #[test]
    fn a_non_empty_before_and_empty_harvest_is_attached() {
        assert_eq!(
            classify_ownership(&[42], &[], None, 1_000),
            Ownership::Attached
        );
    }

    #[test]
    fn every_new_process_is_owned() {
        let candidates = vec![
            candidate(11, 2_000, Some("svchost.exe")),
            candidate(12, 2_100, Some("svchost.exe")),
        ];
        assert_eq!(
            classify_ownership(&[42], &candidates, None, 1_000),
            Ownership::Owned(vec![11, 12]),
            "all new processes of the activation are kept"
        );
    }

    #[test]
    fn an_automation_launch_is_preferred_to_a_users_launch() {
        let candidates = vec![
            candidate(11, 2_000, Some("explorer.exe")),
            candidate(12, 2_100, Some("svchost.exe")),
        ];
        assert_eq!(
            classify_ownership(&[42], &candidates, None, 1_000),
            Ownership::Owned(vec![12]),
            "a concurrent user launch from Explorer is not claimed"
        );
    }

    #[test]
    fn a_com_handle_pid_is_owned_even_when_the_harvest_missed_it() {
        assert_eq!(
            classify_ownership(&[], &[], Some(77), 1_000),
            Ownership::Owned(vec![77])
        );
    }

    #[test]
    fn a_process_older_than_the_activation_is_not_new() {
        let candidates = vec![candidate(11, 1, None)];
        assert_eq!(
            classify_ownership(&[42], &candidates, None, 100_000_000),
            Ownership::Attached,
            "a process that began long before activation is not ours"
        );
    }
}
