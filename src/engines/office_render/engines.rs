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

/// How long the engines are kept after each family's last page, which is the
/// tray's `Engine → Office Engine TTL` setting — the one Office setting, asked
/// here beside LibreOffice's engine thread (see `libreoffice_render`).
///
/// Read rather than captured, so a change applies to engines that are already
/// warm: the worker asks this of every engine it holds whenever it looks, and a
/// configuration change wakes it to look.
fn engine_idle() -> EngineIdle {
    CONFIG
        .lock()
        .map(|config| config.office_engine_idle)
        .unwrap_or(EngineIdle::Away)
}

/// The value that switches macro execution off entirely.
const MSO_AUTOMATION_SECURITY_FORCE_DISABLE: i32 = 3;

/// The window class Office shows its progress bars in — the wide, short
/// "Publishing…" window an export puts on the desktop. See
/// [`ProgressWindowHider`].
///
/// It is the class that is matched and not the title: a title is the machine's
/// language, and this is not.
const MSO_PROGRESS_WINDOW_CLASS: &str = "CMsoProgressBarWindow";
/// How long the progress hider waits on its thread's queue between looks at the
/// render it is watching. It is woken by the events it is hooked to, so this is
/// only how promptly it notices that the render is over.
const PROGRESS_WAIT_MS: u32 = 5;
/// How often the progress hider sweeps the process's windows as well as watching
/// for them being shown. The event is what makes the bar never part of a frame;
/// the sweep is what does not depend on an event arriving.
const PROGRESS_SWEEP_INTERVAL: Duration = Duration::from_millis(100);
/// The longest class name `GetClassNameW` is given room for.
const MAX_CLASS_NAME: usize = 256;

// ------------------------------------------------------------------ engines

/// An automation instance, and what it takes to leave it as it was found.
pub(super) struct Engine {
    app_kind: OfficeApp,
    app: Object,
    /// Whether the instance was already running for the user when it was reached.
    /// Such an instance is never hidden, never quit, and never ended.
    pub(super) attached: bool,
    /// The processes this app started, when it started them: what may be ended if the
    /// engine stops answering, and what must never be ended otherwise. Empty while an
    /// owned activation's process is still starting — `pending_id` keeps it watched.
    pub(super) owned_pids: Vec<u32>,
    /// The pending activation record watching this engine's still-starting process.
    pending_id: Option<u64>,
    /// The pre-activation timestamp a still-pending process must have started after.
    pending_cutoff: Option<u64>,
    /// When this engine last drew a page. Each family's engine is on its own
    /// clock, so the family asked for most recently is the one that outlives the
    /// others rather than one idle time standing for all of them.
    pub(super) idle_since: Instant,
    /// Whether the automation settings a render needs are on the instance right
    /// now. They are taken for a render and put back when it is over, so this is
    /// `false` whenever the engine is sitting idle — which is what an engine kept
    /// for an hour, or for good, spends almost all of its life doing.
    settings_taken: bool,
    /// What the instance said about those settings before the render took them,
    /// read fresh for each render rather than once at creation.
    previous_alerts: Option<VARIANT>,
    previous_security: Option<VARIANT>,
    /// Whether this engine is being let go because it refused a page rather than
    /// because it has been idle. A refusal is what an instance that has lost its
    /// automation state answers with, and it is ended rather than quit — see
    /// [`Self::abandon`] and the drop below.
    abandoned: bool,
}

/// Whether an engine of `app_kind` is let go: `idle` has expired and, where that is the away
/// timer, the local preview is not showing a document of the family.
///
/// `Away` spares the family the hover or pin on this process's screen is drawn by; an unused
/// sibling family is still let go. `Seconds` and `Indefinite` keep their own answers unchanged.
pub(super) fn the_engine_is_idle(
    idle: EngineIdle,
    app_kind: OfficeApp,
    idle_for: Duration,
) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
        && !(idle == EngineIdle::Away && a_local_preview_shows_family(app_kind))
}

/// The processes of `image_name` that were not running before an automation object was
/// created, looked for over a brief window after it returns.
///
/// COM activation can return once the object is registered while the application's
/// process is still appearing in a process snapshot, so the process is not looked for
/// only once. The worker is apartment-threaded and pumps messages while it looks, so the
/// server is not held up by the wait.
const OWNED_PID_HARVEST_WINDOW: Duration = Duration::from_millis(500);
const OWNED_PID_HARVEST_POLL_MS: u32 = 25;

/// How far a process's start time may fall before the timestamp taken just before
/// `CoCreateInstance` and still belong to that activation. Both are read from the same
/// system clock, but rounding at their two edges can move one by a few milliseconds.
const OWNERSHIP_SKEW_TICKS: u64 = 20_000_000;

/// How long an abandoned activation is watched for an Office process that appears
/// after the worker that asked for it has been given up on.
const PENDING_ACTIVATION_GRACE: Duration = Duration::from_secs(10);
const PENDING_SWEEP_INTERVAL: Duration = Duration::from_millis(200);
/// The longest after its activation a late Office process can still be swept: an
/// activation abandoned long afterwards must not reach processes another app's
/// automation began in the meantime.
const ACTIVATION_SPAWN_WINDOW_TICKS: u64 = 150_000_000; // 15 seconds

fn activation_sweep_upper_bound(cutoff: u64, now: u64) -> u64 {
    now.min(cutoff.saturating_add(ACTIVATION_SPAWN_WINDOW_TICKS))
}

/// A process that appeared after an activation, as ownership sees it.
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

fn is_new_since(created: u64, cutoff: u64) -> bool {
    created != 0 && created.saturating_add(OWNERSHIP_SKEW_TICKS) >= cutoff
}

fn is_automation_launched(parent_image: Option<&str>) -> bool {
    parent_image.is_some_and(|parent| parent.eq_ignore_ascii_case("svchost.exe"))
}

fn is_explorer_launched(parent_image: Option<&str>) -> bool {
    parent_image.is_some_and(|parent| parent.eq_ignore_ascii_case("explorer.exe"))
}

/// Decide whether an activation attached to the user's instance or owns new processes.
///
/// Pure so the rule can be tested without Office: an empty `before` never answers
/// `Attached` — an instance that did not exist before `CoCreateInstance` succeeded is this
/// app's own even while its process has not shown up yet — and a non-empty `before` with
/// nothing new is the user's own instance. Every new process is listed, with automation
/// launches (DCOM's `svchost.exe` parent) preferred over a concurrent user launch from
/// `explorer.exe`.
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

/// The window handle an automation object exposes, where its family exposes one.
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

/// The process id of the automation object's own window, when the family exposes one and
/// the window belongs to a fresh process of that family.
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

/// Collect every new process of `image_name` that appears during the harvest window.
///
/// The poll does not stop at the first one: an Office activation can bring up more than
/// one process, and the ones that appeared are all adopted before anything else is asked
/// of the instance.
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
    id: u64,
    image: &'static str,
    cutoff: u64,
    before_pids: Vec<u32>,
    abandoned_after: Option<u64>,
    remove_at: Option<Instant>,
}

static NEXT_PENDING_ID: AtomicU64 = AtomicU64::new(1);
static PENDING_SWEEPER_RUNNING: AtomicBool = AtomicBool::new(false);
static PENDING_ACTIVATIONS: Lazy<Mutex<Vec<PendingActivation>>> =
    Lazy::new(|| Mutex::new(Vec::new()));

fn pending_lock() -> std::sync::MutexGuard<'static, Vec<PendingActivation>> {
    PENDING_ACTIVATIONS
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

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

/// Remove a pending activation once its engine has resolved. `false` means it was already
/// abandoned while the activation was in flight.
fn complete_pending(id: u64) -> bool {
    let mut pending = pending_lock();
    let Some(position) = pending.iter().position(|entry| entry.id == id) else {
        return false;
    };
    let entry = pending.remove(position);
    entry.abandoned_after.is_none()
}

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

fn ensure_pending_sweeper() {
    if PENDING_SWEEPER_RUNNING.swap(true, Ordering::AcqRel) {
        return;
    }
    std::thread::spawn(pending_sweeper_main);
}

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

/// End DCOM-launched Office processes that appeared for an abandoned activation, and drop
/// pending records whose grace window is over.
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

/// End every Office automation process this app started and recorded, waiting for each to
/// go, and sweep any abandoned activation whose process appears late.
///
/// Scoped to the three Office images rather than `terminate_all_owned`: a worker given up
/// on, an Office tier switched off, or the app shutting down while the worker is stuck is
/// about Office, and must never end the LibreOffice engine, a WebView2 browser, a converter
/// or a player the rest of the app is holding.
pub(super) fn end_owned_office() {
    for app in [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint] {
        engine_processes::end_recorded(app.image_name());
    }
    abandon_all_pending();
}

/// Whether this process's own preview — the hover or the pin on its screen — is showing a
/// document of `app_kind`'s family.
///
/// **This process's preview only**, so a detached window spares the engine its own pin is drawn
/// by and never one another process is showing.
fn a_local_preview_shows_family(app_kind: OfficeApp) -> bool {
    crate::ui::preview_window::a_local_preview_shows(|path| {
        crate::formats::office_formats::app_for(path) == Some(app_kind)
    })
}

impl Engine {
    pub(super) fn create(app_kind: OfficeApp) -> Option<Self> {
        let image = app_kind.image_name();

        // What is running before the instance is created, and when that snapshot was
        // taken, so the processes this app starts can be told from the user's own —
        // including one that starts slowly and is not yet in a snapshot when
        // `CoCreateInstance` returns.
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

        // Ask the automation object for its own window first (the exact process that
        // answered), and fall back to every new process of this family that appeared
        // over the harvest window. A process that was not there before activation and
        // began at or after it is this app's: an instance that did not exist before
        // `CoCreateInstance` succeeded is ours even while its process is still starting.
        let com_pid = owned_pid_from_com(&app, app_kind, &before, cutoff);
        let candidates = harvest_new_processes(image, &before, cutoff);
        let ownership = classify_ownership(&before, &candidates, com_pid, cutoff);

        let keep_pending = matches!(&ownership, Ownership::Owned(pids) if pids.is_empty());
        if !keep_pending && !complete_pending(pending_id) {
            // The activation was abandoned while it was still starting. Whatever
            // appeared belongs to the abandoned activation's sweeper, not to this stale
            // worker.
            return None;
        }

        let (attached, owned_pids) = match ownership {
            Ownership::Attached => (true, Vec::new()),
            Ownership::Owned(pids) => (false, pids),
        };
        for pid in &owned_pids {
            engine_processes::record(image, *pid);
        }

        // An instance the user already had open is never hidden: hiding it would take
        // their windows away. One this app started is hidden here, before it can show.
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

    /// Resolve an owned engine whose process had not appeared when activation returned:
    /// ask COM for its window once more and take one process snapshot. Called on every
    /// render step and before the engine is dropped, so a slow-spawning Office process is
    /// still hidden, recorded, adopted and cleaned up.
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

        // What a render needs of the instance it runs in is taken for the render
        // and put back as soon as it is over. Nothing of the user's is therefore
        // held reconfigured while the engine sits warm between documents, which is
        // what an engine kept for an hour — or for good — would otherwise be doing
        // for almost the whole of its life.
        self.take_settings();

        // The one part of a render that is on screen is Office's own progress
        // window, and only for a process this app started — see
        // `ProgressWindowHider`.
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

    /// The whole document as one PDF, for a pin's Full Mode viewer: the same
    /// hygiene as `render`, over the export that lays out every page, slide or
    /// sheet rather than the first one.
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

    /// Suppress dialogs and switch macros off for the render that is about to run,
    /// keeping what the instance said so it can be put back.
    ///
    /// These are read here rather than once at creation because they are not the
    /// engine's to hold. An instance may be the user's own Word or Excel, which
    /// they may have changed themselves since the engine was created, and what is
    /// put back afterwards should be what the instance says now rather than what it
    /// said an hour ago.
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

    /// Put back what [`Self::take_settings`] kept, leaving the process warm.
    ///
    /// This is the state an engine kept for a long time rests in: the settings
    /// belong to a render rather than to a process, and an instance that is doing
    /// nothing this app's business has no business holding another application's
    /// dialogs off or its macros switched off.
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

    /// Whether this engine has been kept as long as the settings say it may be.
    ///
    /// Two rules, one per value of the family's TTL setting. An engine set to `Away` is let go
    /// once the run has gone the AFK timer without hover, preview or pin activity, with its idle
    /// time not consulted at all — except for the family the local hover or pin preview is still
    /// showing, which is spared while it stays on screen; any other value is the idle time the
    /// engine is kept by, and `Indefinitely` one that never has.
    ///
    /// What is let go of is the engine rather than what it drew: a rendered page is held in
    /// `RENDERS` and not in the automation object, so a preview on screen stays on screen
    /// while the engine that produced it goes.
    fn is_idle(&self) -> bool {
        the_engine_is_idle(engine_idle(), self.app_kind, self.idle_since.elapsed())
    }

    /// Let go of an engine that has just refused a page.
    ///
    /// The process this app started is ended rather than asked to quit: a quit is
    /// another call into the instance that refused — and an unanswered one holds
    /// the worker for as long as it is waited on — while the instance is one
    /// nothing is owed to, since it holds no document of the user's. An instance
    /// the user is working in is never one this app created, and is not ended by
    /// this: `attached` is what stops it, the same as everywhere else.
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
            // The process never showed while this engine lived: keep the activation
            // watched so one that appears late is still swept.
            abandon_pending(id);
        }

        // The user's own instance is left as it was found: only the settings a render
        // took are put back, and it is never hidden, quit or ended.
        if self.attached {
            self.restore_settings();
            return;
        }

        // An engine that refused a page and is this app's own process is ended
        // where it stands: asking it to quit costs seconds when it does not
        // answer — the quit is pumped for a while before the process is ended
        // anyway — and there is nothing to put back in a process that is about to
        // go. Every process recorded for it is ended, not only the first.
        if self.abandoned {
            for pid in &self.owned_pids {
                engine_processes::terminate_owned(*pid);
            }
            return;
        }

        // Alerts stay suppressed across `Quit`: putting them back first lets Word pop a
        // Save or Recovery dialog that the Quit then waits on forever. Nothing of the
        // settings is put back in a process that is about to go.
        let _ = self.app.set("DisplayAlerts", alerts_off(self.app_kind));
        self.settings_taken = false;
        self.previous_alerts = None;
        self.previous_security = None;

        let _ = self.app.call("Quit", &[]);

        for pid in self.owned_pids.clone() {
            let created = engine_processes::recorded_created(pid).filter(|&created| created != 0);
            // An Office application finishes quitting while its automation client
            // is pumping: one that is told to quit and then abandoned can sit there
            // for good, which is what an Excel instance left behind every time
            // looks like. So the quit is given a moment of pumping, and a process
            // that is still there after it — one this app started, and verified as
            // still being that application — is ended rather than left running.
            if wait_for_exit(pid, created) {
                engine_processes::forget(pid);
            } else {
                // Still there after being asked to quit, so it is ended rather than
                // left running. What it costs if it outlasts that too is a record
                // kept until something sees it gone, which is what stops the next
                // engine of this family from being started beside it.
                engine_processes::terminate_owned(pid);
            }
        }
    }
}

/// The engines the tier is holding, one per family.
///
/// A family's engine is only ever asked for its own documents — Word cannot open
/// a workbook and Excel cannot open a deck — so one slot for the whole tier meant
/// a folder holding one of each cost an Office start every time the pointer
/// crossed between them, with the family it had just left quit on the way out.
/// Each family keeps its own engine instead: three at the very most, since three
/// is how many families a preview can ask about, and only for the ones actually
/// being asked for pages.
///
/// Each is let go on its own clock rather than the tier having one idle time
/// between them, so the family last asked for is the one that outlives the rest.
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

    /// The three slots, for the sweeps that act on every engine rather than on
    /// one family's.
    fn all_mut(&mut self) -> [&mut Option<Engine>; 3] {
        [&mut self.word, &mut self.excel, &mut self.powerpoint]
    }

    pub(super) fn iter(&self) -> impl Iterator<Item = &Engine> {
        [&self.word, &self.excel, &self.powerpoint]
            .into_iter()
            .flatten()
    }

    /// Whether any engine has gone long enough without a page to be let go.
    pub(super) fn has_idle(&self) -> bool {
        self.iter().any(Engine::is_idle)
    }

    /// How long until the next held engine may be let go, or `None` when nothing is owed:
    /// no engine is held, every one is kept indefinitely, or the only deadlines belong to
    /// families a local preview is still showing (whose going wakes the worker).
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

    /// Let go of every engine that has been idle long enough. Each drop is a COM
    /// call of its own, which is why the caller does this inside the work marker.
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

    /// Let go of every engine that is left, which is what the worker does as it
    /// ends: the thread owns them, so they go with it.
    pub(super) fn drop_all(&mut self) {
        for engine in self.all_mut() {
            *engine = None;
        }
    }

    /// Let go of every engine an abandoned worker owns: each is dropped with its
    /// abandonment flag set, so its own processes are ended without asking a dead COM
    /// object to quit, and without touching the current worker's state.
    pub(super) fn abandon_and_drop_all(&mut self) {
        for engine in self.all_mut() {
            if let Some(engine) = engine.take() {
                engine.abandon();
            }
        }
    }
}

/// Give a process a moment to exit, pumping messages while it does — which is what
/// an Office application that has been asked to quit may be waiting for. `true`
/// when that same process is gone: the identity check is the recorded start time, not
/// the bare id, so an id that has been handed to another process does not hold the
/// wait open.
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

/// Take Office's own progress window off the screen for as long as a render lasts.
///
/// Exporting a page is work Office shows a progress bar for — the wide, short
/// "Publishing…" window in the middle of the desktop — and it shows it whether or
/// not the application it belongs to is visible, and through every setting this
/// engine holds: alerts, screen updating and the automation security mode were all
/// measured against it, and none of them keeps it off the screen. What the window
/// is, though, is a progress bar — nothing about the export depends on it being
/// seen — so it is hidden while the render runs. It is hidden only in a process
/// this app started: an instance the user is working in keeps every window it
/// owns, the same as it keeps its dialogs and its macros.
struct ProgressWindowHider {
    stop: Arc<AtomicBool>,
    thread: Option<std::thread::JoinHandle<()>>,
}

impl ProgressWindowHider {
    fn new(pid: u32) -> Self {
        let stop = Arc::new(AtomicBool::new(false));
        let watching = Arc::clone(&stop);
        let thread = std::thread::spawn(move || {
            unsafe {
                // The bar is taken down the moment it is put up, so it is never
                // part of a frame a display is showing: a sweep of the process's
                // windows cannot be that prompt — the bar is up for a moment
                // between the two, and that moment is what a hover used to show —
                // and the sweep below is only what does not depend on an event
                // arriving.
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
                    // The thread has to pump messages for the hook to be called at
                    // all, and what it pumps is nothing else: no window belongs to
                    // this thread.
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
        self.stop.store(true, Ordering::Release);
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}

/// Hide the window an event is about, when it is Office's progress bar.
///
/// The hook this is called by was made for one process's windows, so nothing else
/// can reach it, and only a window being *shown* is reported.
unsafe extern "system" fn progress_window_shown(
    _hook: HWINEVENTHOOK,
    _event: u32,
    window: HWND,
    object: i32,
    child: i32,
    _thread: u32,
    _time: u32,
) {
    // `OBJID_WINDOW` and `CHILDID_SELF`: the bar itself, rather than one of the
    // accessibility objects inside it.
    if object != 0 || child != 0 {
        return;
    }

    hide_when_progress_bar(window);
}

/// Hide one window, when it is the progress bar of the process being watched.
/// Every other window is left where it is and the walk goes on: a window that is
/// not this one says nothing about the windows after it.
unsafe extern "system" fn hide_progress_window(window: HWND, pid: LPARAM) -> BOOL {
    let mut owner = 0u32;
    GetWindowThreadProcessId(window, Some(&mut owner));
    if owner == pid.0 as u32 {
        hide_when_progress_bar(window);
    }

    BOOL(1)
}

/// Take a window off the screen when it is Office's progress bar and it is on it.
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
