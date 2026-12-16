//! The processes this app starts, and how they are made to go with it.
//!
//! What this app starts would otherwise outlive it: the Office application that
//! draws a document's page, the browser that draws an SVG document, the player a
//! video preview runs in, and the probes that size one. Each of them is ended where
//! it is ended deliberately — an engine let go for idle, a player stopped — and what
//! this module is for is the ways an app does not get to choose: ended from Task
//! Manager, taken down by a crash, closed by a logoff.
//!
//! Two mechanisms, covering different halves of that.
//!
//! A job object holds every process adopted here, with `KILL_ON_JOB_CLOSE` set. The
//! handle is never closed by this app, so what closes it is this process ending —
//! however it ends — and the system ends everything in the job with it. That is the
//! only mechanism that asks nothing of a process that is dying, which is exactly
//! what a crash is: nothing of ours runs, and the OS does the rest.
//!
//! A record on disk covers what the job cannot: a process the job would not take,
//! and a process left by a run of this app that is already gone. Each run writes
//! what it started to `%LOCALAPPDATA%\rust-hover-preview\engines\<pid>.state`, and
//! the next run reads every file there — ending what the runs that are gone left
//! behind, and leaving alone what a run that is still alive is holding, because
//! another session of the same user is another run and its engines are its own.
//!
//! What is never done is acting on a process id by itself. An id recorded hours ago
//! may belong to something else by now, so a record is acted on only when the
//! process still runs the image the record names *and* started when the record says
//! it did. The browser is the one thing looked for by name, and it is found by its
//! parent — one of our own runs — with the further condition that that run is dead:
//! a live parent means the browser belongs to an app that is running, which is not
//! ours to end.

#[cfg(test)]
use std::cell::RefCell;
use std::ffi::c_void;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::{Duration, Instant};

#[cfg(not(test))]
use directories::BaseDirs;
use once_cell::sync::Lazy;
use windows::core::PCWSTR;
use windows::Win32::Foundation::{CloseHandle, FILETIME, HANDLE};
use windows::Win32::System::Diagnostics::ToolHelp::{
    CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W, TH32CS_SNAPPROCESS,
};
use windows::Win32::System::JobObjects::{
    AssignProcessToJobObject, CreateJobObjectW, JobObjectExtendedLimitInformation,
    SetInformationJobObject, JOBOBJECT_EXTENDED_LIMIT_INFORMATION,
    JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
};
use windows::Win32::System::Threading::{
    GetCurrentProcess, GetExitCodeProcess, GetProcessTimes, OpenProcess,
    QueryFullProcessImageNameW, TerminateProcess, PROCESS_NAME_WIN32,
    PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_SET_QUOTA, PROCESS_TERMINATE,
};

/// The browser the animated-document engine runs as, by image name.
pub const BROWSER_IMAGE: &str = "msedgewebview2.exe";

/// How a console program of this app's is started: without a console window of its own.
///
/// Every engine here that is asked for a file rather than for a document — `magick.exe` above
/// all, and FFmpeg's `ffprobe` and `ffplay` — is a console program, and this app is not: a
/// console program started by a program that has no console is given one of its own by
/// Windows, which is a window that appears for as long as the launch lasts. What says no to it
/// is this flag, on every spawn of one; a program that draws its own window, like the Office
/// applications and LibreOffice's launcher, is a program of the other kind and is started as
/// it is.
pub const CREATE_NO_WINDOW: u32 = 0x0800_0000;

/// A `Command` for a program that must not put a window on the screen: the flag above, where
/// there is a flag to set, and an ordinary command everywhere else.
///
/// Every console program this app or its tests start goes through here rather than through
/// `Command::new` - a probe, an engine, an installer, a stand-in process a test needs to be a
/// real process - because the one thing all of them have in common is that a window appearing
/// for as long as the launch lasts is the last thing any of them wants, and in a test suite it
/// is a console window flashing over whatever the machine is doing, taking the keyboard with
/// it. A program that draws a window of its own is unaffected either way.
pub fn hidden_command(program: impl AsRef<std::ffi::OsStr>) -> std::process::Command {
    let mut command = std::process::Command::new(program);

    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        command.creation_flags(CREATE_NO_WINDOW);
    }

    command
}

/// The longest image path `QueryFullProcessImageNameW` is given room for.
const MAX_IMAGE_PATH: usize = 260;

/// What `GetExitCodeProcess` reports for a process that is still running.
const STILL_ACTIVE: u32 = 259;

/// How long a process that has been asked to end is given to go. A terminate is a
/// request, and what waits on it here is the start of its replacement: two engines
/// of one family at once is the thing being avoided, so the wait is short and the
/// answer to a process that outlasts it is to start nothing.
const PROCESS_GONE_WAIT: Duration = Duration::from_secs(2);

/// How often the wait above looks.
const PROCESS_GONE_POLL: Duration = Duration::from_millis(25);

// ------------------------------------------------------------------- the job

/// The job every process adopted here is put in, or nothing when one could not be
/// made — which costs the immediate end a crash would otherwise get, and nothing
/// else, since the record below is the other half.
///
/// The handle is kept as a number so that it can live in a `static`, and it is
/// deliberately never closed: closing it is what ends every process in the job, and
/// what closes it is this process ending, which is when that is wanted.
static JOB: Lazy<Option<usize>> = Lazy::new(create_job);

fn job() -> Option<HANDLE> {
    JOB.map(|handle| HANDLE(handle as *mut c_void))
}

fn create_job() -> Option<usize> {
    unsafe {
        let job = CreateJobObjectW(None, PCWSTR::null()).ok()?;

        let mut limits = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;

        let set = SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            std::ptr::addr_of!(limits).cast(),
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        );

        if set.is_err() {
            let _ = CloseHandle(job);
            return None;
        }

        Some(job.0 as usize)
    }
}

/// Put a process in the job, so that whatever ends this app ends it too.
///
/// Best effort, and only ever a process this app started: a refusal — a process
/// already inside a job that will not nest is the way that happens — costs the
/// immediate end and leaves the record to do it on the next start, so nothing here
/// is reported. What is adopted without being recorded is a probe — the `ffprobe`
/// and the cropdetect `ffmpeg` a video's geometry is read by — which lives a few
/// dozen milliseconds and has no window to leave behind: writing one down would be a
/// record made and struck off again inside the hover that started it.
pub fn adopt(pid: u32) -> bool {
    let Some(job) = job() else {
        return false;
    };

    unsafe {
        let Ok(process) = OpenProcess(PROCESS_SET_QUOTA | PROCESS_TERMINATE, false, pid) else {
            return false;
        };

        let adopted = AssignProcessToJobObject(job, process).is_ok();
        let _ = CloseHandle(process);

        adopted
    }
}

// --------------------------------------------------------------- the records

/// What a recorded process is, which is what decides how far an ending reaches.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// An engine: a process that draws something for this app, ended with its tier
    /// when that tier is let go of — including every one of them at once.
    Engine,
    /// The player a video preview runs in. It is the picture the user is watching,
    /// so what ends it is its hover ending and not a tier going away.
    Player,
}

/// A process this app started, and what it takes to know it again later.
struct Owned {
    /// The image it runs, by file name, which is also what says what it is: Word,
    /// Excel, PowerPoint, the browser, the player.
    image: String,
    pid: u32,
    /// When the process started, in the ticks the state file carries. Zero when that
    /// could not be read, which is a record that can only be matched by name.
    created: u64,
    kind: Kind,
}

static OWNED: Lazy<Mutex<Vec<Owned>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// A lock the tests that stand a real process in for an engine take, so that one of them runs
/// at a time.
///
/// The record above is one list for the whole process and the stand-ins every engine's tests
/// use are the same image — `ping.exe`, the sleep Windows ships — so two of those tests
/// running at once is one test's ending reaching another test's process: a sweep of every
/// recorded engine ends a stand-in another test is still waiting on, and a test that answers
/// the wrong status fails in a way that says nothing about the code it is testing. Nothing in
/// the app shares a stand-in; only the tests do, and only because a stand-in is a real process
/// and the record is process-wide. Held for the length of one test, which is under a second.
#[cfg(test)]
pub(crate) static STAND_IN: Mutex<()> = Mutex::new(());

/// Take charge of an engine this app started: put it in the job, hold it, and write
/// it down.
pub fn record(image: &str, pid: u32) {
    record_as(Kind::Engine, image, pid);
}

/// Take charge of the player a video preview runs in.
///
/// Written down the way an engine is, so that a run which never got to end it —
/// killed, crashed, or closed with the player still up — is answered for by the next
/// one. It is the record that makes this worth doing where the job alone was not:
/// the job takes the player with the app, but a process the job would not take is a
/// looping player left on screen, and the only thing that reaches one of those is
/// the next run.
///
/// The kind is the difference that matters: the player is held in the same list as
/// the engines and is kept out of `terminate_all_owned`, because a preview type
/// switched off or a worker given up on is nothing to do with a video that is
/// playing.
pub fn record_player(image: &str, pid: u32) {
    record_as(Kind::Player, image, pid);
}

fn record_as(kind: Kind, image: &str, pid: u32) {
    if pid == 0 {
        return;
    }

    adopt(pid);

    let created = creation_time(pid).unwrap_or(0);
    if let Ok(mut owned) = OWNED.lock() {
        // The record that is already there is the record this would write, and the file is
        // the expensive part of this: what a start path asks twice about one process is a
        // whole file rewritten with no line of it changed. Everything the file carries is
        // what is compared — the image, the id, the moment it started and what it is — so
        // a record that says something else about the same process is still written.
        let held = owned.iter().any(|held| {
            held.pid == pid && held.created == created && held.kind == kind && held.image == image
        });
        if held {
            return;
        }

        owned.retain(|owned| owned.pid != pid);
        owned.push(Owned {
            image: image.to_string(),
            pid,
            created,
            kind,
        });
    }

    persist();
}

/// Stop holding a process, which is what a caller does once it has seen it go.
///
/// Nothing is written here, and that is the point. What the file is for is the process that
/// may still be running when this run does not get to end it, and a line naming a process
/// that has ended is one the next run passes over: the reaper acts through
/// `terminate_verified`, which matches the image and the start time before it touches
/// anything, so a stale line is inert by construction. The next record rewrites the file
/// whole anyway, so all this leaves behind is a file that names an engine that is gone until
/// then. What it saves is the write that made every engine stopped, and every video hover
/// ended, two writes rather than one: what stays is the start, which is the half whose
/// durability is the point.
pub fn forget(pid: u32) {
    if let Ok(mut owned) = OWNED.lock() {
        owned.retain(|owned| owned.pid != pid);
    }
}

/// End a process this app started, if it is still there and still the one recorded.
/// `true` when it is gone — ended here, or already gone when it was asked about.
///
/// A record is kept while the process it names may still be alive, because a
/// terminate is a request: what has to know about a process that has not gone yet is
/// whatever is about to start its replacement.
pub fn terminate_owned(pid: u32) -> bool {
    let Some((image, created)) = record_of(pid) else {
        return true;
    };

    let requested = terminate_verified(pid, &image, (created != 0).then_some(created));
    let gone = !is_running(pid);

    if gone {
        forget(pid);
    }

    requested || gone
}

/// End every engine this app started that is still recorded.
///
/// Engines and not everything held: the player a video preview runs in is recorded
/// too, and it is the one process in this list the user is looking at. What this is
/// called for is a tier being let go of — a preview type switched off in the tray, a
/// worker given up on — and a video that is playing has nothing to do with either.
/// What ends a player is its hover ending, and what answers for one this app never
/// got to end is the record.
pub fn terminate_all_owned() {
    for pid in recorded_pids(None, Some(Kind::Engine)) {
        terminate_owned(pid);
    }
}

/// End whatever this app still holds that runs this image, and say whether anything
/// of it is left.
///
/// This is what keeps one engine per family: a process this app started for a family
/// is ended here, and its replacement is started only once it is gone. What the
/// answer is used for is refusing to start a second engine beside one that would not
/// end — a preview that does not render this time, which is nothing next to two
/// Office processes on the machine.
pub fn end_recorded(image: &str) -> bool {
    let pids = recorded_pids(Some(image), None);
    if pids.is_empty() {
        return true;
    }

    for pid in &pids {
        terminate_owned(*pid);
    }

    let deadline = Instant::now() + PROCESS_GONE_WAIT;
    for pid in &pids {
        while is_running(*pid) && Instant::now() < deadline {
            std::thread::sleep(PROCESS_GONE_POLL);
        }
    }

    pids.into_iter().all(|pid| {
        let gone = !is_running(pid);
        if gone {
            forget(pid);
        }

        gone
    })
}

/// Whether this process is one this app began for a film and is still running: the question a
/// window's owner is asked where a window under the pointer has to be told from a program standing
/// over the pin (see `pin_chrome_occluded`).
///
/// The record is the app's own — the players `record_player` took charge of and nothing has
/// confirmed gone — and the live check is what keeps a record whose id a program has since been
/// given from answering for that program.
pub fn holds_a_player(pid: u32) -> bool {
    pid != 0 && recorded_pids(None, Some(Kind::Player)).contains(&pid) && is_running(pid)
}

fn record_of(pid: u32) -> Option<(String, u64)> {
    let owned = OWNED.lock().ok()?;

    owned
        .iter()
        .find(|owned| owned.pid == pid)
        .map(|owned| (owned.image.clone(), owned.created))
}

/// The ids this app is holding, for one image or for all of them, and for one kind of
/// process or for both.
fn recorded_pids(image: Option<&str>, kind: Option<Kind>) -> Vec<u32> {
    OWNED
        .lock()
        .map(|owned| {
            owned
                .iter()
                .filter(|owned| match image {
                    Some(image) => owned.image.eq_ignore_ascii_case(image),
                    None => true,
                })
                .filter(|owned| kind.is_none_or(|kind| owned.kind == kind))
                .map(|owned| owned.pid)
                .collect()
        })
        .unwrap_or_default()
}

// --------------------------------------------------------------- the record on disk

/// The folder the run files live in.
///
/// `RHP_ENGINE_STATE` names a folder for one run, the way `RHP_WEBVIEW_PROFILE` names
/// a profile, and it is there for the same reason: a run must be able to reap what it
/// wrote without being confused with the records of the app somebody is actually
/// running. A *test* names its folder on its own thread instead, because the
/// environment is one value for the whole process (see `StateFolderOfItsOwn`), and a
/// test build that names nothing at all falls back to a folder of the tests' own,
/// never the machine's — the folder a run of the app is reaping from.
fn state_folder() -> Option<PathBuf> {
    #[cfg(test)]
    {
        if let Some(folder) = TEST_FOLDER.with(|held| held.borrow().clone()) {
            return Some(folder);
        }
    }

    if let Some(folder) = std::env::var_os("RHP_ENGINE_STATE") {
        return Some(PathBuf::from(folder));
    }

    #[cfg(test)]
    {
        Some(test_folder())
    }

    #[cfg(not(test))]
    match crate::paths::data_root() {
        Some(portable) => Some(portable.join("engines")),
        None => Some(
            BaseDirs::new()?
                .data_local_dir()
                .join("rust-hover-preview")
                .join("engines"),
        ),
    }
}

/// Where a test build keeps its run files while a test does not name a folder of its
/// own: one folder of the tests' own, never the machine's.
#[cfg(test)]
fn test_folder() -> PathBuf {
    std::env::temp_dir()
        .join(format!("rust-hover-preview-tests-{}", std::process::id()))
        .join("engines")
}

/// The run-files folder a test has stood in, in place for as long as the guard lives.
///
/// **It is the thread's rather than the process's, and that is the whole of what it is for.** A
/// test that asks whether the folder holds a file — and one does, because the file's absence is
/// what proves a record was not written (see `a_record_is_written_once_and_a_forget_is_not_a_write`)
/// — is asking about a folder no other test may write into. Names for this folder lived in the
/// environment, which is one value for every thread in the process: a test running beside this one
/// that records a player of its own (the preview window's swap tests do, through
/// `note_player_started`) wrote a line into the folder whose file was just proved absent, and the
/// absence went with it — a flake, in a file nothing about the test's own subject had changed. A
/// folder kept on the test's own thread is not reachable from another test's, so the answer is the
/// test's own again.
///
/// The configuration's folder of its own is process-wide with a turn against it, and it can be,
/// because the only tests that read that one are the tests that take the turn (see
/// `ConfigFolderOfItsOwn`).
#[cfg(test)]
struct StateFolderOfItsOwn {
    /// What was standing on this thread before, put back as the guard goes.
    previous: Option<PathBuf>,
}

#[cfg(test)]
impl StateFolderOfItsOwn {
    /// Stand `folder` in as the folder this thread's run files live in.
    fn stood_at(folder: PathBuf) -> Self {
        let previous = TEST_FOLDER.with(|held| held.replace(Some(folder)));

        Self { previous }
    }
}

#[cfg(test)]
impl Drop for StateFolderOfItsOwn {
    fn drop(&mut self) {
        TEST_FOLDER.with(|held| *held.borrow_mut() = self.previous.take());
    }
}

#[cfg(test)]
thread_local! {
    /// The folder `state_folder` answers a thread whose test has stood one in, and nothing on a
    /// thread that has not (see `StateFolderOfItsOwn`).
    static TEST_FOLDER: RefCell<Option<PathBuf>> = const { RefCell::new(None) };
}

/// This run's file, named by its own process id.
fn run_file() -> Option<PathBuf> {
    Some(state_folder()?.join(format!("{}.state", std::process::id())))
}

/// Write what this run is holding, so that a run which never gets to end them can
/// still be answered for.
///
/// Best effort, and rewritten whole rather than appended to: a file written while a
/// process is being started is the file as it was a moment ago, which is the half
/// that matters — what it leaves off is a process nobody recorded, which is what a
/// crash between the two would have left anyway.
fn persist() {
    let Some(path) = run_file() else {
        return;
    };
    let Some(folder) = path.parent() else {
        return;
    };

    if std::fs::create_dir_all(folder).is_err() {
        return;
    }

    let mut text = format!("run {} {}\n", std::process::id(), creation_time_self());

    if let Ok(owned) = OWNED.lock() {
        for owned in owned.iter() {
            text.push_str(&format!(
                "engine {} {} {}\n",
                owned.image, owned.pid, owned.created
            ));
        }
    }

    let _ = std::fs::write(&path, text);
}

/// End what the runs that are gone left behind, and take their files with them.
///
/// Called once at startup, before anything of this run can start a process: what a
/// previous run could not end — because it was killed, or crashed, or lost power —
/// is ended here instead, and it is ended before this run could add another beside
/// it.
pub fn reap_leftovers() {
    let Some(folder) = state_folder() else {
        return;
    };
    let Ok(entries) = std::fs::read_dir(&folder) else {
        return;
    };

    for entry in entries.flatten() {
        let path = entry.path();
        if path.extension().and_then(|extension| extension.to_str()) != Some("state") {
            continue;
        }

        let Ok(text) = std::fs::read_to_string(&path) else {
            continue;
        };

        // A file whose run is still alive is that run's. Another session of the same
        // user is another run, and what it is holding is not this one's to end.
        if run_is_alive(&text) {
            continue;
        }

        reap(&text);
        let _ = std::fs::remove_file(&path);
    }
}

/// Whether the run that wrote this file is still that process, rather than one that
/// has since been given its id.
fn run_is_alive(text: &str) -> bool {
    let Some((pid, created)) = run_line(text) else {
        return false;
    };

    // A run whose own start could not be read is one that cannot be told from a
    // process that took its id, and a file that cannot be vouched for is one this
    // leaves alone: what that costs is a file left lying, which is nothing next to
    // ending a process that is not ours.
    created != 0 && process_matches(pid, created)
}

/// End the engines a run recorded, and the browser it was playing documents in.
fn reap(text: &str) {
    for line in text.lines() {
        let Some((image, pid, created)) = engine_line(line) else {
            continue;
        };

        terminate_verified(pid, &image, (created != 0).then_some(created));
    }

    if let Some((run_pid, _)) = run_line(text) {
        end_browsers_started_by(run_pid);
    }
}

/// End the browsers started by a run that is over.
///
/// The browser is the one process looked for by name, and what makes that safe is
/// the two conditions together: its parent is one of our own runs, and that run is
/// gone. A live parent is an app that is running — another session's, or this run's
/// own before it has closed its engine — and a browser it is holding is not ours to
/// end. The browser's own children are its business: ending it ends them.
pub fn end_browsers_started_by(run_pid: u32) {
    if run_pid == 0 || is_running(run_pid) {
        return;
    }

    for pid in processes_named_by_parent(BROWSER_IMAGE, run_pid) {
        terminate_verified(pid, BROWSER_IMAGE, None);
    }
}

/// End every browser this app started, whether or not it was recorded.
///
/// The browser is the one process looked for by name, and the parent is what makes
/// that safe: a browser the WebView2 loader starts runs as a child of the process
/// that asked for it, and a browser started by anything else is a child of that
/// something else. What this catches is the engine whose browser could not be told
/// apart from an earlier one's — which is a browser that was never recorded, and so
/// would otherwise be left to the next run's reaper.
pub fn end_our_browsers() {
    for pid in processes_named_by_parent(BROWSER_IMAGE, std::process::id()) {
        terminate_verified(pid, BROWSER_IMAGE, None);
    }
}

/// The process ids of the folders a previous run left its browser's state in.
///
/// Every folder under the browser's profile root was made by one of our runs and
/// named for the run that made it, so a folder that is not this run's names a run
/// whose browser may still be holding it. This is what reaches a browser left by a
/// version of this app that did not write a record of it.
pub fn stale_run_pids(root: &Path) -> Vec<u32> {
    let ours = std::process::id();
    let Ok(entries) = std::fs::read_dir(root) else {
        return Vec::new();
    };

    entries
        .flatten()
        .filter(|entry| entry.path().is_dir())
        // A folder is named for its run, and a pin's PDF viewer keeps one of its own beside the
        // hover engine's (`<pid>-pin`): the run is the number the name begins with either way.
        .filter_map(|entry| {
            let name = entry.file_name().to_string_lossy().to_string();
            name.split('-').next()?.parse::<u32>().ok()
        })
        .filter(|pid| *pid != ours)
        .collect()
}

/// The run line of a state file: the process that wrote it, and when it started.
fn run_line(text: &str) -> Option<(u32, u64)> {
    let line = text.lines().find(|line| line.starts_with("run "))?;
    let mut parts = line.split_whitespace();

    if parts.next()? != "run" {
        return None;
    }

    let pid = parts.next()?.parse().ok()?;
    let created = parts.next()?.parse().ok()?;

    Some((pid, created))
}

/// An engine line of a state file: the image it runs, its id, and when it started.
fn engine_line(line: &str) -> Option<(String, u32, u64)> {
    let mut parts = line.split_whitespace();

    if parts.next()? != "engine" {
        return None;
    }

    let image = parts.next()?.to_string();
    let pid = parts.next()?.parse().ok()?;
    let created = parts.next()?.parse().ok()?;

    Some((image, pid, created))
}

// ------------------------------------------------------------- the processes

/// End a process, having first confirmed it is the one the record names.
///
/// The creation time is the half that makes this safe to do to an id read from a
/// file: ids are recycled, and the name alone is not enough when the process being
/// asked about was recorded hours ago. A record without one — the start could not be
/// read when it was written — is matched by name, which is what the callers that
/// hold a process in hand can afford and a file cannot.
pub fn terminate_verified(pid: u32, image: &str, created: Option<u64>) -> bool {
    unsafe {
        let Ok(process) = OpenProcess(
            PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION,
            false,
            pid,
        ) else {
            // One that cannot be opened is one that is gone, or one that is not ours
            // to end; either way there is nothing here to do.
            return false;
        };

        let named = image_path(process)
            .map(|path| file_name(&path).eq_ignore_ascii_case(image))
            .unwrap_or(false);
        let same = created.is_none_or(|created| creation_time_of(process) == Some(created));

        let ended = named && same && TerminateProcess(process, 1).is_ok();
        // **And whether the end was answered, where a trace asked for it.** A process is ended with a
        // request, and what is written beside the request is whether it had taken effect by the time
        // the call returned — read as an exit code rather than waited for, because a wait is the one
        // thing this road cannot have and the handle here carries no right to make one anyway. It is
        // the same read a sweep makes of a process it is not sure about (see `is_running`). Nothing is
        // done with the answer but record it: a kill nobody confirmed is a process that may still be
        // holding what it held.
        let mut code = 0u32;
        let confirmed =
            ended && GetExitCodeProcess(process, &mut code).is_ok() && code != STILL_ACTIVE;
        if ended && crate::ui::preview_window::playback_trace_asked() {
            crate::ui::preview_window::note_a_playback_trace_line(&format!(
                "kill {image} pid {pid} confirmed {}",
                confirmed as u8
            ));
        }
        let _ = CloseHandle(process);

        ended
    }
}

/// The executable a process is running, by its whole path, where that can be read.
///
/// **The path as Windows gives it and not its last element**, because the one caller reads it
/// beside a session identifier to say what that identifier's image really is: a name alone
/// cannot be told from another build's, and the identifier's own copy of the path is the
/// machine's device spelling of it rather than a path anybody can look at (see
/// `ui::preview_window::audio_session`). Nothing but a traced line is ever given it, so an
/// untraced run opens no handle here at all.
pub fn image_path_of(pid: u32) -> Option<String> {
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let image = image_path(process);
        let _ = CloseHandle(process);

        image
    }
}

/// Whether a process is still running, by id. One that cannot be opened is one that
/// is gone.
pub fn is_running(pid: u32) -> bool {
    unsafe {
        let Ok(process) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
            return false;
        };

        let mut code = 0u32;
        let running = GetExitCodeProcess(process, &mut code).is_ok() && code == STILL_ACTIVE;
        let _ = CloseHandle(process);

        running
    }
}

/// Whether the process with this id is that same process: the id and the moment it
/// started, together.
fn process_matches(pid: u32, created: u64) -> bool {
    unsafe {
        let Ok(process) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
            return false;
        };

        let matches = creation_time_of(process) == Some(created);
        let _ = CloseHandle(process);

        matches
    }
}

/// The processes running an image of this name, by executable name.
pub fn processes_named(image_name: &str) -> Vec<u32> {
    processes_with_parent(image_name)
        .into_iter()
        .map(|(pid, _)| pid)
        .collect()
}

/// The processes running an image of this name whose parent is `parent`.
pub fn processes_named_by_parent(image_name: &str, parent: u32) -> Vec<u32> {
    processes_with_parent(image_name)
        .into_iter()
        .filter(|(_, found_parent)| *found_parent == parent)
        .map(|(pid, _)| pid)
        .collect()
}

/// The processes running an image of this name, each with the process that started
/// it.
fn processes_with_parent(image_name: &str) -> Vec<(u32, u32)> {
    every_process()
        .into_iter()
        .filter(|(_, _, name)| name.trim_end_matches('\0').eq_ignore_ascii_case(image_name))
        .map(|(pid, parent, _)| (pid, parent))
        .collect()
}

/// The processes `parent` started, whatever image each of them is running.
///
/// **Which processes a pid started is not in any record this app keeps** — `note_player_process`
/// records a player and its creation time and nothing of its children — so it is walked from the
/// machine when it is asked for. Its one caller asks once per launch and only where a traced run
/// found no audio session for a player at all: a session belongs to the pid that made it, and the
/// mixer can group a child's session under its parent, so counting the sessions of a player's
/// children is what separates "nothing was ever started" from "something started where nobody
/// looked" (see `ui::preview_window::audio_session`).
pub fn children_of(parent: u32) -> Vec<u32> {
    every_process()
        .into_iter()
        .filter(|(_, found_parent, _)| *found_parent == parent)
        .map(|(pid, _, _)| pid)
        .collect()
}

/// Every process the machine is running, by id, in one snapshot — `None` where the machine
/// would not list them.
///
/// **A snapshot rather than `is_running` per id**, because the ids asked about here are the pids a
/// mixer's audio sessions were listed under rather than this app's own engines: a process this app
/// may not open a handle to is not a process that has ended, and a session written as dead by an
/// access refusal would be a finding invented by the reader. A tool-help snapshot lists what is
/// running whatever a handle to it would have answered, and a machine always has processes, so an
/// empty list is the machine's own refusal and is said as nothing rather than as every process on
/// it having ended.
pub fn running() -> Option<Vec<u32>> {
    let running: Vec<u32> = every_process().into_iter().map(|(pid, _, _)| pid).collect();

    (!running.is_empty()).then_some(running)
}

/// Every process on the machine, each with the process that started it and the image it is running.
fn every_process() -> Vec<(u32, u32, String)> {
    let mut found = Vec::new();

    unsafe {
        let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0) else {
            return found;
        };

        let mut entry = PROCESSENTRY32W {
            dwSize: std::mem::size_of::<PROCESSENTRY32W>() as u32,
            ..Default::default()
        };

        if Process32FirstW(snapshot, &mut entry).is_ok() {
            loop {
                found.push((
                    entry.th32ProcessID,
                    entry.th32ParentProcessID,
                    String::from_utf16_lossy(&entry.szExeFile),
                ));
                if Process32NextW(snapshot, &mut entry).is_err() {
                    break;
                }
            }
        }

        let _ = CloseHandle(snapshot);
    }

    found
}

/// When a process started, in the ticks a `FILETIME` counts. Nothing when that
/// cannot be read.
fn creation_time(pid: u32) -> Option<u64> {
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let created = creation_time_of(process);
        let _ = CloseHandle(process);

        created
    }
}

/// When this process started.
fn creation_time_self() -> u64 {
    unsafe { creation_time_of(GetCurrentProcess()).unwrap_or(0) }
}

fn creation_time_of(process: HANDLE) -> Option<u64> {
    let mut created = FILETIME::default();
    let mut exited = FILETIME::default();
    let mut kernel = FILETIME::default();
    let mut user = FILETIME::default();

    unsafe {
        GetProcessTimes(process, &mut created, &mut exited, &mut kernel, &mut user).ok()?;
    }

    Some(((created.dwHighDateTime as u64) << 32) | created.dwLowDateTime as u64)
}

fn image_path(process: HANDLE) -> Option<String> {
    let mut name = [0u16; MAX_IMAGE_PATH];
    let mut length = name.len() as u32;

    unsafe {
        QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        )
        .ok()?;
    }

    Some(String::from_utf16_lossy(&name[..length as usize]))
}

/// A path's last element, which is what a record names an image by: what is stored
/// is the name and not the folder, so an Office installed somewhere else is still
/// the same application.
fn file_name(path: &str) -> &str {
    path.rsplit(['\\', '/']).next().unwrap_or(path)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_lines_a_state_file_is_made_of() {
        let text = "run 4242 133700\nengine EXCEL.EXE 5150 133800\nengine msedgewebview2.exe 5151 133900\n";

        assert_eq!(run_line(text), Some((4242, 133700)));
        assert_eq!(
            engine_line("engine EXCEL.EXE 5150 133800"),
            Some(("EXCEL.EXE".to_string(), 5150, 133800))
        );
        assert_eq!(engine_line("run 4242 133700"), None);
        assert_eq!(run_line("engine EXCEL.EXE 5150 133800"), None);
    }

    /// A file whose run cannot be vouched for is left alone rather than acted on:
    /// what it costs is a file left lying, which is nothing next to ending a process
    /// that is not ours.
    #[test]
    fn a_run_with_no_start_time_is_not_taken_for_a_live_one() {
        assert!(!run_is_alive("run 4242 0\n"));
        assert!(!run_is_alive("run 4242\n"));
        assert!(!run_is_alive(""));
    }

    #[test]
    fn reads_an_image_by_its_last_element() {
        assert_eq!(file_name(r"C:\Program Files\Office\EXCEL.EXE"), "EXCEL.EXE");
        assert_eq!(file_name("msedgewebview2.exe"), "msedgewebview2.exe");
        assert_eq!(file_name(""), "");
    }

    /// This process is one the module can answer for: the checks the reaper is built
    /// on, against something whose answers are known.
    #[test]
    fn knows_this_process_is_running_and_when_it_started() {
        let pid = std::process::id();
        let created = creation_time(pid).expect("a start time for this process");

        assert!(is_running(pid));
        assert!(process_matches(pid, created));
        assert!(!process_matches(pid, created + 1), "a different process");
        assert_eq!(creation_time_self(), created);
    }

    /// The two answers a session is read against: the image a pid is running, whole, and the set of
    /// processes still there — the second one holding the first one's pid, since this process is one
    /// of them.
    #[test]
    fn knows_this_processes_image_and_the_processes_still_running() {
        let pid = std::process::id();
        let image = image_path_of(pid).expect("this process's own image");

        assert_eq!(
            file_name(&image),
            file_name(
                &std::env::current_exe()
                    .expect("this process's own path")
                    .to_string_lossy()
            ),
            "the whole path of the image this process is running"
        );
        assert!(
            running().is_some_and(|running| running.contains(&pid)),
            "a snapshot of every process on the machine, this one among them"
        );
        assert_eq!(
            image_path_of(0),
            None,
            "an id no process holds has no image"
        );
    }

    /// The one thing that makes an id from a file safe to act on: a process that is
    /// not the one recorded is never ended.
    #[test]
    fn will_not_end_a_process_that_is_not_the_one_recorded() {
        let pid = std::process::id();
        let created = creation_time(pid).expect("a start time for this process");
        let image = unsafe { image_path(GetCurrentProcess()) }
            .map(|path| file_name(&path).to_string())
            .expect("this process's own image");

        assert!(
            !terminate_verified(pid, "not-our-image.exe", Some(created)),
            "an image that does not match"
        );
        assert!(
            !terminate_verified(pid, &image, Some(created + 1)),
            "a start time that does not match, image and all"
        );
        assert!(is_running(pid), "and it is still running");
    }

    /// A process that stays up long enough to be asked about, standing in for an
    /// engine: what the reaper does to one it was told about is the same whatever the
    /// process is, and a test is not going to start an Office application to find out.
    fn stand_in() -> std::process::Child {
        hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a stand-in process")
    }

    /// The image name a record for this process would carry.
    fn image_of(pid: u32) -> String {
        let process = unsafe { OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) }
            .expect("the stand-in to be openable");
        let image = image_path(process)
            .map(|path| file_name(&path).to_string())
            .expect("its image");

        unsafe {
            let _ = CloseHandle(process);
        }

        image
    }

    /// The whole point of the reaper, and the line it must not cross: what a run that
    /// is gone left behind is ended, and what a run that is still alive is holding is
    /// not touched — another session of the same user is another run.
    ///
    /// One test rather than two, because the two halves are one walk of one folder. It holds the
    /// stand-ins' lock because the processes it reaps are the stand-ins every other engine's test
    /// is using, and the folder it reaps from is the thread's own rather than the environment's for
    /// the reason `StateFolderOfItsOwn` gives.
    #[test]
    fn reaps_a_run_that_is_gone_and_leaves_a_live_one_alone() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut abandoned = stand_in();
        let mut held = stand_in();

        // One run that is gone — an id no process holds — holding the first process,
        // and one that is alive — this one — holding the second.
        std::fs::write(
            folder.join("gone.state"),
            format!(
                "run 999999999 1\nengine {} {} {}\n",
                image_of(abandoned.id()),
                abandoned.id(),
                creation_time(abandoned.id()).expect("a start time")
            ),
        )
        .expect("a written file");
        std::fs::write(
            folder.join("live.state"),
            format!(
                "run {} {}\nengine {} {} {}\n",
                std::process::id(),
                creation_time_self(),
                image_of(held.id()),
                held.id(),
                creation_time(held.id()).expect("a start time")
            ),
        )
        .expect("a written file");

        reap_leftovers();

        assert!(
            !is_running(abandoned.id()),
            "the abandoned process is ended"
        );
        assert!(is_running(held.id()), "the one a live run holds is not");
        assert!(
            !folder.join("gone.state").exists(),
            "and its file goes with it"
        );
        assert!(
            folder.join("live.state").exists(),
            "a run that is alive keeps its file"
        );

        let _ = held.kill();
        let _ = held.wait();
        let _ = abandoned.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// What a run writes down is what it has started, and what it writes is written when
    /// the file would change: a record the file already carries is not written again, and a
    /// process let go of is not struck out of the file at all — a line naming a process that
    /// has ended is one the reaper passes over, so the write that would remove it buys
    /// nothing and costs a disk write for every engine stopped and every video hover ended.
    ///
    /// The file's absence is what proves a write did not happen. Equal bytes say nothing
    /// either way, and a write puts the file back.
    #[test]
    fn a_record_is_written_once_and_a_forget_is_not_a_write() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-record-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut engine = stand_in();
        let pid = engine.id();
        let file = folder.join(format!("{}.state", std::process::id()));

        record("ping.exe", pid);

        let written = std::fs::read_to_string(&file).expect("the record this run wrote");
        assert!(
            written.contains(&format!("engine ping.exe {pid} ")),
            "the process that was started is what is written down: {written}"
        );

        // The same process, the same image, the same start: there is nothing in the file
        // this would change.
        std::fs::remove_file(&file).expect("the file this run wrote");
        record("ping.exe", pid);
        assert!(!file.exists(), "a record already held is not written again");

        // And the end of a process is not an event the file records: what is held is dropped,
        // which is all any caller of `forget` is asking for.
        forget(pid);
        assert!(record_of(pid).is_none(), "the process is no longer held");

        // What is written is written for a process that is not in the file yet — and it is
        // written whole, so what a run has let go of by then is not in it any more.
        let mut second = stand_in();
        let second_pid = second.id();
        record("ping.exe", second_pid);

        let written = std::fs::read_to_string(&file).expect("the record the second start wrote");
        assert!(
            written.contains(&format!("engine ping.exe {second_pid} ")),
            "the second process is written down: {written}"
        );
        assert!(
            !written
                .lines()
                .any(|line| line.starts_with("engine") && line.contains(&pid.to_string())),
            "and the one that was let go of is not: {written}"
        );

        std::fs::remove_file(&file).expect("the record the second start wrote");
        forget(second_pid);
        assert!(
            !file.exists(),
            "nothing is written to say a process has ended"
        );

        let _ = engine.kill();
        let _ = engine.wait();
        let _ = second.kill();
        let _ = second.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// The folder a test stands in is its own thread's, and that is what makes the assertion above
    /// answerable: another test running beside this one records players of its own, and every one
    /// of those records would otherwise be written into the folder this test is asking about — a
    /// file it has just proved absent, put back under it.
    ///
    /// Nothing here stands a real process in, so the stand-ins' lock is not taken: what the two
    /// records name is a pair of ids no process holds, which is the shape a test build's noted
    /// players already have (see `spawn_player`).
    #[test]
    fn a_record_from_beside_a_test_does_not_reach_the_folder_it_stood_in() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-record-tests")
            .join(format!("{}-guard", std::process::id()));
        let _ = std::fs::remove_dir_all(&folder);
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        // A record this thread makes is this folder's, which is what says the folder is standing.
        let mine = 0x7fff_ff01;
        record("ping.exe", mine);
        let file = folder.join(format!("{}.state", std::process::id()));
        let written =
            std::fs::read_to_string(&file).expect("the file this test's own record wrote");
        assert!(
            written.contains(&format!("engine ping.exe {mine} ")),
            "the record this test made is in the folder it stood in: {written}"
        );

        // And one made beside it is not: it goes to the folder a test build uses when no folder is
        // stood in at all, because nothing a thread holds is visible from another thread.
        let theirs = 0x7fff_ff02;
        std::thread::spawn(move || record("beside.exe", theirs))
            .join()
            .expect("the thread beside this one");

        let written =
            std::fs::read_to_string(&file).expect("the file this test's own record wrote");
        assert!(
            !written.contains("beside.exe"),
            "a record from beside this test does not reach the folder it stood in: {written}"
        );

        // The record beside it was written somewhere — a test's records are not simply dropped —
        // and where it went is the folder every other test build record goes to.
        let beside = test_folder().join(format!("{}.state", std::process::id()));
        let written =
            std::fs::read_to_string(&beside).expect("the file the record beside this test wrote");
        assert!(
            written.contains("beside.exe"),
            "the record made beside this test is written where a test's records go: {written}"
        );

        forget(mine);
        forget(theirs);
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// The folder a test build falls back to is one of the tests' own, never the
    /// machine's: the folder a run of the app somebody is actually running is reaping
    /// from, which a test must not write into.
    ///
    /// No stand-ins' lock is taken here: what it reads is the fallback for a run that names nothing,
    /// and no test names a folder in the environment any more — a folder stood in for a test is its
    /// own thread's (see `StateFolderOfItsOwn`).
    #[test]
    fn a_tests_own_engine_state_folder_is_never_the_machines() {
        let folder = state_folder().expect("a state folder of the test's own");

        let machine = directories::BaseDirs::new()
            .expect("the machine's folders")
            .data_local_dir()
            .join("rust-hover-preview")
            .join("engines");

        assert!(
            !folder.starts_with(&machine),
            "a test's run files are in a folder of the test's own, not the machine's: {}",
            folder.display()
        );
        assert!(
            folder.starts_with(std::env::temp_dir()),
            "and it is one of the tests' own: {}",
            folder.display()
        );
    }
}
