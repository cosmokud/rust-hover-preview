//! Logon scheduled task `\RustHoverPreview` that starts this app elevated at logon.
//!
//! WHY a task: Windows starts `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` with the
//! logged-on token and never raises UAC for it, so a `Run` value whose exe requires administrator
//! rights starts nothing. An elevated logon start needs a mechanism that can carry a run level: a
//! Task Scheduler task with a logon trigger and `/RL HIGHEST` (highest privileges).
//!
//! INVARIANT: one task, one name, root task folder (`task_path` = `\RustHoverPreview`), machine-wide
//! rather than per account: a second account enabling the row replaces the same task rather than
//! adding beside it. The reconciler (`src/app/startup.rs::honour_the_configuration` /
//! `repair_startup_entry`) rewrites it at start and on tray-menu open when it does not start the
//! running copy.
//!
//! GOTCHA: registering/removing needs an elevated token. Measured on Windows 11: `schtasks /Create`
//! and `TaskService::RegisterTaskDefinition` return `E_ACCESSDENIED` for a `HighestAvailable`
//! principal in the root folder, and `LeastPrivilege` in the root is refused too — the root folder
//! ACL decides, not the run level. Writes map `E_ACCESSDENIED` to `Refused::NeedsElevation`; the
//! caller raises the prompt (`src/app/startup.rs::raise_to_elevation`).
//!
//! GOTCHA: COM must be initialized on the calling thread — `CoCreateInstance` returns
//! `CO_E_NOTINITIALIZED` on a thread that never joined an apartment. Two task-writing threads run
//! before the tray's `CoInitializeEx`: the elevated helper (one write, then exit) and the startup
//! reconciler. `connect` puts the process in an MTA via `CoIncrementMTAUsage` without moving the
//! calling thread.
//!
//! Reading needs no elevation: the Task Scheduler service exports a task's XML to readers of the
//! folder and mirrors it at `%SystemRoot%\System32\Tasks\<name>` (UTF-16). `facts` asks the
//! service first and falls back to the file, letting the tray draw its checkmark without a prompt.
//!
//! WHY hand-written XML (`document`) instead of `ITaskDefinition`: a definition built through the
//! COM setters is eight interfaces and a dozen property setters, each a place to set a value the
//! platform reinterprets; this text is the document `schtasks /XML` and `Export-ScheduledTask`
//! produce, in one place, held to `tests::the_document_is_one_the_task_scheduler_itself_takes`
//! (the service's own `SetXmlText` parser). What the document declares:
//! - logon trigger for one account (`src/app/elevation.rs::desktop_user_name`), so two accounts
//!   each start one copy;
//! - principal `HighestAvailable` + `InteractiveToken` (raised split token of an administrator's
//!   own logon, no prompt);
//! - `MultipleInstancesPolicy` `IgnoreNew` (no duplicate start);
//! - `ExecutionTimeLimit` `PT0S` = no limit (Task Scheduler would otherwise end a tray after three
//!   days);
//! - `DisallowStartIfOnBatteries`/`StopIfGoingOnBatteries` false (laptops at logon run on battery);
//! - no restart-on-failure (a restart loop over a broken install is worse than one failed start);
//! - remaining settings spelled out explicitly at Task Scheduler defaults (no hard terminate, no
//!   idle/network/wake conditions, allow on-demand, enabled, not hidden, priority 7).
//!
//! GOTCHA: `Exec/Command` is a path, not a command line: written unquoted (`plain_path` + XML
//! escape) — quotes would become part of the path. `WorkingDirectory` is the exe's parent (`C:\`
//! fallback when `parent()` is `None`).

use std::path::{Path, PathBuf};
use std::sync::OnceLock;

use windows::core::{BSTR, VARIANT};
use windows::Win32::Foundation::VARIANT_BOOL;
use windows::Win32::System::Com::{CoCreateInstance, CoIncrementMTAUsage, CLSCTX_INPROC_SERVER};
use windows::Win32::System::TaskScheduler::{
    ITaskService, TaskScheduler, TASK_CREATE_OR_UPDATE, TASK_LOGON_INTERACTIVE_TOKEN,
};

/// Task name in the root folder (`task_path` = `\RustHoverPreview`); the identity every reader of
/// the task uses.
pub(crate) const TASK_NAME: &str = "RustHoverPreview";

/// Description Task Scheduler displays for the task.
const TASK_DESCRIPTION: &str =
    "Starts Rust Hover Preview when you sign in, with administrator rights \
     (the tray's System -> Run as Administrator row).";

/// Why a task write did not happen (or was not confirmed).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Refused {
    /// Task Scheduler returned `E_ACCESSDENIED` for this process's token: the write needs an
    /// elevated process (the ordinary answer for an unelevated run).
    NeedsElevation,
    /// The machine refused or the COM call failed for another reason: policy, broken/unreachable
    /// Task Scheduler, COM init failure, or a failing `SetEnabled`.
    /// GOTCHA: not a no-write guarantee — `register` returns this from `SetEnabled` after
    /// `RegisterTaskDefinition` already wrote the definition.
    NoWrite,
}

/// What the machine holds about the task, read without elevation (`facts`).
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub(crate) struct Facts {
    /// Whether a task named `TASK_NAME` exists.
    pub present: bool,
    /// Whether a logon may start it: `Settings/Enabled` AND `LogonTrigger/Enabled` (a missing
    /// element defaults to enabled; `read_through_the_service` lets the task's own `Enabled()`
    /// override the XML-derived value). A present but disabled task starts nothing, like a `Run`
    /// value Windows was told not to run.
    pub enabled: bool,
    /// Whether `RunLevel` is `HighestAvailable` — the only setting that makes a logon start this
    /// app as administrator.
    pub elevated: bool,
    /// Path in the first `Command` element (the action this app writes), trimmed; `None` when
    /// absent or empty.
    pub command: Option<String>,
}

impl Facts {
    /// Whether a logon would start *this* copy elevated: present, enabled, `HighestAvailable`, and
    /// `command` names the same file as `exe` (`same_path`).
    /// CONTRACT: drives the tray's `Run as Administrator` row
    /// (`src/app/startup.rs::machine` -> `Machine::elevated`) and a start/reconcile check before
    /// deciding there is nothing to write.
    pub(crate) fn starts_this_copy(&self, exe: &Path) -> bool {
        if !(self.present && self.enabled && self.elevated) {
            return false;
        }

        self.command
            .as_deref()
            .is_some_and(|command| same_path(command, exe))
    }
}

/// Task Scheduler path in the root folder: `\<TASK_NAME>`.
fn task_path() -> String {
    format!("\\{TASK_NAME}")
}

/// Where the Task Scheduler service mirrors the task XML
/// (`%SystemRoot%\System32\Tasks\<TASK_NAME>`), readable unelevated.
/// CONTRACT: `None` when `SystemRoot` is unset.
fn stored_file() -> Option<PathBuf> {
    let root = std::env::var_os("SystemRoot")?;
    Some(
        PathBuf::from(root)
            .join("System32")
            .join("Tasks")
            .join(TASK_NAME),
    )
}

/// What the machine holds about the task; defaults (`present: false`) if neither source answers.
///
/// ORDER: the service is asked first (`read_through_the_service`) because it reflects tasks
/// registered and then edited in Task Scheduler; the service's mirrored file (`read_the_file`) is
/// the fallback when the service refuses this process (broken service, policy).
/// GOTCHA: the file is written at registration and on service-applied changes; a change the
/// service did not write back leaves a stale document. That surfaces as an old path (a
/// false-negative checkmark), which the reconciler rewrites — never as a checkmark that lies about
/// a task.
pub(crate) fn facts() -> Facts {
    read_through_the_service()
        .or_else(read_the_file)
        .unwrap_or_default()
}

/// Ask the Task Scheduler service for the task's XML and `Enabled()` flag; `None` on any failure
/// or if the XML is not a task document.
fn read_through_the_service() -> Option<Facts> {
    let service = connect()?;

    // SAFETY: the folder path is a live BSTR owned by this call; the returned interface is used
    // only for the reads below.
    let folder = unsafe { service.GetFolder(&BSTR::from("\\")) }.ok()?;
    // SAFETY: as above; a missing task returns Err rather than a null interface.
    let task = unsafe { folder.GetTask(&BSTR::from(TASK_NAME)) }.ok()?;

    // SAFETY: `task` is a live registered task; `Xml` returns a BSTR owned by this call.
    let xml = unsafe { task.Xml() }.ok()?;
    // SAFETY: `Enabled` is a `VARIANT_BOOL` out-parameter call on the live task interface.
    let enabled = unsafe { task.Enabled() }.map(|flags| flags.as_bool());

    let facts = facts_of_xml(&xml.to_string())?;

    Some(Facts {
        present: true,
        enabled: enabled.unwrap_or(facts.enabled),
        ..facts
    })
}

/// Read the task from the service's mirrored file (`stored_file`); `None` if missing, unreadable,
/// or not a task document.
fn read_the_file() -> Option<Facts> {
    let bytes = std::fs::read(stored_file()?).ok()?;
    let text = decode_utf16(&bytes)?;

    // The file is named for the task and is the service's own record, so its presence means the
    // task exists and the document supplies the rest. A truncated or half-written file (power loss)
    // fails `facts_of_xml` and yields `None`, which `facts` treats as absent — never as a task of
    // the wrong kind.
    facts_of_xml(&text)
}

/// Parse an exported Task Scheduler XML document into `Facts`; `None` if the text is not
/// well-formed XML or its root element is not `Task`.
///
/// CONTRACT: elements are matched by local name, namespace-agnostic (roxmltree `has_tag_name`
/// with no namespace), so the default task namespace does not matter.
pub(crate) fn facts_of_xml(text: &str) -> Option<Facts> {
    let document = roxmltree::Document::parse(text).ok()?;
    let root = document.root_element();

    // A non-`Task` root is rejected rather than read with defaults filled in: the result decides
    // whether the tray claims a logon will start this app.
    if !root.has_tag_name("Task") {
        return None;
    }

    let node = |name: &str| root.descendants().find(|node| node.has_tag_name(name));

    // GOTCHA: two `Enabled` elements mean different things and both must be true:
    // `Settings/Enabled` (Task Scheduler's Disable / Settings -> Apps -> Startup switch) and
    // `LogonTrigger/Enabled` (whether this trigger fires). A task whose trigger is off starts
    // nothing, so `enabled` requires both.
    let truthy = |node: Option<roxmltree::Node<'_, '_>>| {
        node.and_then(|element| element.text())
            .map(|text| text.trim().eq_ignore_ascii_case("true"))
    };

    let enabled = truthy(node("Settings").and_then(|settings| {
        settings
            .children()
            .find(|child| child.has_tag_name("Enabled"))
    }))
    // Missing Settings/Enabled uses Task Scheduler's default: enabled.
    .unwrap_or(true)
        && truthy(node("LogonTrigger").and_then(|trigger| {
            trigger
                .children()
                .find(|child| child.has_tag_name("Enabled"))
        }))
        // Missing trigger Enabled fires.
        .unwrap_or(true);

    // `RunLevel` must be exactly `HighestAvailable` (ASCII case-insensitive).
    let elevated = node("RunLevel")
        .and_then(|element| element.text())
        .is_some_and(|text| text.trim().eq_ignore_ascii_case("HighestAvailable"));

    // First `Command` element = the action this app wrote. A task edited to hold several actions is
    // judged by its first (the one a logon runs first).
    let command = node("Command")
        .and_then(|element| element.text())
        .map(|text| text.trim().to_string())
        .filter(|text| !text.is_empty());

    Some(Facts {
        present: true,
        enabled,
        elevated,
        command,
    })
}

/// Decode a Task Scheduler task file: UTF-16LE with optional leading `FF FE` BOM; invalid code
/// units become U+FFFD via `from_utf16_lossy`.
/// GOTCHA: a trailing odd byte is dropped by `as_chunks::<2>()`, and a big-endian `FE FF` BOM is not
/// handled. CONTRACT: always returns `Some`.
fn decode_utf16(bytes: &[u8]) -> Option<String> {
    let body = bytes.strip_prefix(&[0xFF, 0xFE]).unwrap_or(bytes);
    let units: Vec<u16> = body
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .collect();

    Some(String::from_utf16_lossy(&units))
}

/// Register (or replace) the task from `document(exe, user)` and enable it.
///
/// CONTRACT: `user` is the desktop account whose logon starts the app
/// (`src/app/startup.rs::enable_the_task` passes `elevation::desktop_user_name`), not necessarily
/// this process's own account — an elevated helper may answer another account's prompt whose logon
/// nobody sits at (`src/app/elevation.rs`).
/// ORDER: `RegisterTaskDefinition` with `TASK_CREATE_OR_UPDATE` + `TASK_LOGON_INTERACTIVE_TOKEN`,
/// then `SetEnabled(true)` (a replaced task could be disabled).
/// ERRORS: `E_ACCESSDENIED` -> `Refused::NeedsElevation`; any other failure -> `Refused::NoWrite`.
pub(crate) fn register(exe: &Path, user: &str) -> Result<(), Refused> {
    let service = connect().ok_or(Refused::NoWrite)?;

    // SAFETY: each interface is a live member of the one above it; each call's error maps to
    // `Refused::NoWrite`.
    let (folder, definition) = unsafe {
        let root = service
            .GetFolder(&BSTR::from("\\"))
            .map_err(|_| Refused::NoWrite)?;
        let definition = service.NewTask(0).map_err(|_| Refused::NoWrite)?;

        // The document is the whole definition: `SetXmlText` parses it and replaces any
        // setter-built state.
        definition
            .SetXmlText(&BSTR::from(document(exe, user)))
            .map_err(|_| Refused::NoWrite)?;

        (root, definition)
    };

    // SAFETY: `definition` was just built above and is not shared; every VARIANT argument is a
    // temporary alive for the call.
    let registered = unsafe {
        folder.RegisterTaskDefinition(
            &BSTR::from(task_path()),
            &definition,
            TASK_CREATE_OR_UPDATE.0,
            &VARIANT::from(user),
            &VARIANT::default(),
            TASK_LOGON_INTERACTIVE_TOKEN,
            &VARIANT::default(),
        )
    };

    let task = registered.map_err(|error| {
        // Only `E_ACCESSDENIED` is actionable by callers (raise elevation); anything else is
        // `NoWrite`.
        if error.code() == windows::Win32::Foundation::E_ACCESSDENIED {
            Refused::NeedsElevation
        } else {
            Refused::NoWrite
        }
    })?;

    // SAFETY: `task` is the live registered task; `VARIANT_BOOL(-1)` is true, the value Task
    // Scheduler's own Enable/Disable switch writes.
    unsafe { task.SetEnabled(VARIANT_BOOL(-1)) }.map_err(|_| Refused::NoWrite)?;

    Ok(())
}

/// Remove the task; an absent task is success.
/// ERRORS: `E_ACCESSDENIED` -> `NeedsElevation`; other failures -> `NoWrite`.
pub(crate) fn unregister() -> Result<(), Refused> {
    let service = connect().ok_or(Refused::NoWrite)?;

    // SAFETY: `root` is a live folder interface; `DeleteTask` on a missing name returns an error
    // handled below as already removed.
    let deleted = unsafe {
        let root = service
            .GetFolder(&BSTR::from("\\"))
            .map_err(|_| Refused::NoWrite)?;
        root.DeleteTask(&BSTR::from(TASK_NAME), 0)
    };

    match deleted {
        Ok(()) => Ok(()),
        Err(error) if error.code() == windows::Win32::Foundation::E_ACCESSDENIED => {
            Err(Refused::NeedsElevation)
        }
        // `HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)`: no such task — the state a successful removal
        // leaves behind.
        Err(error)
            if error.code() == windows::Win32::Foundation::ERROR_FILE_NOT_FOUND.to_hresult() =>
        {
            Ok(())
        }
        Err(_) => Err(Refused::NoWrite),
    }
}

/// Start the task now via Task Scheduler's `Run`; used to bring the app back elevated after the
/// `Run as Administrator` row is turned on (`src/app/startup.rs::start_the_task`).
/// CONTRACT: runs the same record that starts at logon, with no parameters like the `Run` value it
/// replaces. ERRORS: any failure -> `Refused::NoWrite`.
pub(crate) fn run_now() -> Result<(), Refused> {
    let service = connect().ok_or(Refused::NoWrite)?;

    // SAFETY: `root` and `task` are live interfaces; `Run` receives an empty `VARIANT` parameter
    // list because the task takes no arguments.
    unsafe {
        let root = service
            .GetFolder(&BSTR::from("\\"))
            .map_err(|_| Refused::NoWrite)?;
        let task = root
            .GetTask(&BSTR::from(TASK_NAME))
            .map_err(|_| Refused::NoWrite)?;

        task.Run(&VARIANT::default())
            .map_err(|_| Refused::NoWrite)?;
    }

    Ok(())
}

/// Connected Task Scheduler COM object for this machine.
///
/// INVARIANT: the process joins an MTA via `CoIncrementMTAUsage` before any `CoCreateInstance`, once
/// per process (`APARTMENT`), so callers may be threads that never called `CoInitializeEx`.
/// GOTCHA: without it `CoCreateInstance` returns `CO_E_NOTINITIALIZED` (measured: `0x800401F0`) on
/// the elevated helper thread and the startup reconciler thread, which both run before the tray's
/// `CoInitializeEx`; such a write was reported as the machine refusing one. `CoIncrementMTAUsage`
/// puts the process in an apartment without moving the calling thread, and a thread that used it
/// can still join its own apartment afterwards (measured: `S_OK`). The MTA usage count is never
/// decremented — the process holds it until exit.
fn connect() -> Option<ITaskService> {
    static APARTMENT: OnceLock<()> = OnceLock::new();

    APARTMENT.get_or_init(|| {
        // SAFETY: no-argument platform call; the returned cookie is process-owned and deliberately
        // never released (no `CoDecrementMTAUsage`).
        let _ = unsafe { CoIncrementMTAUsage() };
    });

    // SAFETY: `TaskScheduler` is a registered COM class (`CLSID_TaskScheduler`), not a pointer; the
    // process MTA was established above, and both call errors map to `None`.
    unsafe {
        let service: ITaskService =
            CoCreateInstance(&TaskScheduler, None, CLSCTX_INPROC_SERVER).ok()?;
        service
            .Connect(
                &VARIANT::default(),
                &VARIANT::default(),
                &VARIANT::default(),
                &VARIANT::default(),
            )
            .ok()?;
        Some(service)
    }
}

/// Build the full Task Scheduler XML document `register` writes for `exe` (action path + working
/// directory) and `user`.
///
/// CONTRACT: `user` appears in both `LogonTrigger/UserId` and `Principal/UserId`, so the task
/// belongs to one account rather than whoever signs in; `command`, `working`, `user` and
/// `description` are XML-escaped (`escape`). GOTCHA: `command` is unquoted; `working` falls back to
/// `C:\` when `exe.parent()` is `None`.
pub(crate) fn document(exe: &Path, user: &str) -> String {
    let command = escape(&crate::paths::plain_path(exe));
    let working = escape(
        &exe.parent()
            .map(crate::paths::plain_path)
            .unwrap_or_else(|| "C:\\".to_string()),
    );

    format!(
        r#"<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Author>Rust Hover Preview</Author>
    <Description>{description}</Description>
    <URI>\{name}</URI>
  </RegistrationInfo>
  <Triggers>
    <LogonTrigger>
      <Enabled>true</Enabled>
      <UserId>{user}</UserId>
    </LogonTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>{user}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>HighestAvailable</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>false</AllowHardTerminate>
    <StartWhenAvailable>false</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <IdleSettings>
      <StopOnIdleEnd>false</StopOnIdleEnd>
      <RestartOnIdle>false</RestartOnIdle>
    </IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Priority>7</Priority>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>{command}</Command>
      <WorkingDirectory>{working}</WorkingDirectory>
    </Exec>
  </Actions>
</Task>
"#,
        description = escape(TASK_DESCRIPTION),
        name = TASK_NAME,
        // Named argument is pre-escaped; `escape` is not called inline inside the format string.
        user = escape(user),
    )
}

/// Escape XML element content: `& < > " '` become `&amp; &lt; &gt; &quot; &apos;`.
fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());

    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            other => out.push(other),
        }
    }

    out
}

/// Whether two spellings name one file as the machine reads paths: compare `plain_path` spellings
/// case-insensitively; if unequal, canonicalize both and compare again (resolves 8.3 short names
/// and junctions).
/// CONTRACT: same rule as `src/app/startup.rs::same_path` for `Run` values; an unresolvable path
/// answers `false` (an entry naming a deleted copy).
fn same_path(registered: &str, running: &Path) -> bool {
    let left = crate::paths::plain_path(Path::new(registered.trim()));
    let right = crate::paths::plain_path(running);

    if left.eq_ignore_ascii_case(&right) {
        return true;
    }

    match (std::fs::canonicalize(&left), std::fs::canonicalize(&right)) {
        (Ok(left), Ok(right)) => {
            crate::paths::plain_path(&left).eq_ignore_ascii_case(&crate::paths::plain_path(&right))
        }
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: `document` -> `facts_of_xml` round-trips all facts: present, enabled,
    /// `HighestAvailable`, unquoted exe path, and `starts_this_copy` true for the same exe and
    /// false for another copy.
    #[test]
    fn the_task_this_app_writes_is_read_back_as_it_was_written() {
        let exe = Path::new(r"C:\Program Files\Rust Hover Preview\rust-hover-preview.exe");
        let xml = document(exe, r"DESKTOP\someone");

        let facts = facts_of_xml(&xml).expect("the document this app writes is one it can read");

        assert!(facts.present, "a document is a task");
        assert!(facts.enabled, "a logon may run it");
        assert!(
            facts.elevated,
            "highest available is the whole point: a logon starts it as an administrator"
        );
        assert_eq!(
            facts.command.as_deref(),
            Some(r"C:\Program Files\Rust Hover Preview\rust-hover-preview.exe"),
            "the action is the exe's path, unquoted, because a path is not a command line"
        );
        assert!(
            facts.starts_this_copy(exe),
            "the task names the copy it was written for"
        );
        assert!(
            !facts.starts_this_copy(Path::new(
                r"C:\Program Files\Other Folder\rust-hover-preview.exe"
            )),
            "and not another copy of the app"
        );
    }

    /// CONTRACT: the account appears in both `LogonTrigger/UserId` and `Principal/UserId`.
    #[test]
    fn the_account_is_in_the_trigger_and_in_the_principal() {
        let xml = document(Path::new(r"C:\app\app.exe"), r"LAPTOP\name");

        assert_eq!(
            xml.matches(r"<UserId>LAPTOP\name</UserId>").count(),
            2,
            "the trigger and the principal both name the account:\n{xml}"
        );
    }

    /// CONTRACT: `& < >` in the exe path and account are XML-escaped in the document and read back
    /// as the original path.
    #[test]
    fn a_path_of_odd_characters_survives_the_document() {
        let exe = Path::new(r"C:\a & b<c>d\app.exe");
        let xml = document(exe, "machine & user");

        assert!(
            !xml.contains("a & b<c>d"),
            "the raw characters are escaped in the document"
        );

        let facts = facts_of_xml(&xml).expect("a document of escaped text is a document");
        assert!(
            facts.starts_this_copy(exe),
            "and reads back as the same path"
        );
    }

    /// CONTRACT: a disabled trigger (`LogonTrigger/Enabled` false) or disabled task makes `enabled`
    /// false and `starts_this_copy` false, mirroring a `Run` value whose `StartupApproved` flag is
    /// off (`src/app/startup.rs::is_entry_enabled`).
    #[test]
    fn a_disabled_task_is_not_one_a_logon_runs() {
        // First replace: LogonTrigger/Enabled off only.
        let xml = document(Path::new(r"C:\app\app.exe"), "user").replace(
            "<Enabled>true</Enabled>\n      <UserId>",
            "<Enabled>false</Enabled>\n      <UserId>",
        );

        let facts = facts_of_xml(&xml).expect("still a document");
        assert!(
            !facts.enabled,
            "a disabled trigger is a task that runs nothing"
        );
        assert!(
            !facts.starts_this_copy(Path::new(r"C:\app\app.exe")),
            "and it is not a machine that starts this app"
        );

        // Second replace: every `<Enabled>true</Enabled>` (trigger + Settings) turned off.
        let xml = document(Path::new(r"C:\app\app.exe"), "user")
            .replace("<Enabled>true</Enabled>", "<Enabled>false</Enabled>");
        let facts = facts_of_xml(&xml).expect("still a document");
        assert!(!facts.enabled, "so is a disabled task");
    }

    /// CONTRACT: `RunLevel` `LeastPrivilege` is not elevated and does not start this copy.
    #[test]
    fn a_task_that_runs_at_the_lowest_level_is_not_an_elevated_start() {
        let xml = document(Path::new(r"C:\app\app.exe"), "user")
            .replace("HighestAvailable", "LeastPrivilege");

        let facts = facts_of_xml(&xml).expect("still a document");
        assert!(!facts.elevated);
        assert!(!facts.starts_this_copy(Path::new(r"C:\app\app.exe")));
    }

    /// CONTRACT: empty/malformed XML, unclosed `<Task>`, and a non-`Task` root holding task-looking
    /// elements all answer `None`.
    #[test]
    fn text_that_is_not_a_task_document_is_not_read_as_one() {
        assert!(facts_of_xml("").is_none());
        assert!(facts_of_xml("not xml at all").is_none());
        assert!(facts_of_xml("<Task>").is_none());
        assert!(
            facts_of_xml(
                "<NotATask><RunLevel>HighestAvailable</RunLevel><Command>C:\\app.exe</Command></NotATask>"
            )
            .is_none(),
            "a document of the right elements under the wrong root is not a task"
        );
    }

    /// CONTRACT: `connect` succeeds on a fresh thread that never called `CoInitializeEx` (relies on
    /// `CoIncrementMTAUsage` in `connect`). Regression guard: without it this answers false, which
    /// used to surface as the machine refusing a write on the elevated helper's thread.
    #[test]
    fn the_task_service_is_reachable_from_a_thread_with_no_apartment_of_its_own() {
        let reached = std::thread::spawn(|| connect().is_some())
            .join()
            .expect("the probe thread answered");

        assert!(
            reached,
            "a thread that has never called CoInitializeEx can still reach the Task Scheduler"
        );
    }

    /// CONTRACT: the service's own `SetXmlText` parses `document(...)`: every element sits where
    /// Task Scheduler expects and no value is out of range. Catches XML the real schema rejects that
    /// `facts_of_xml` would accept.
    #[test]
    fn the_document_is_one_the_task_scheduler_itself_takes() {
        let exe = Path::new(r"C:\Program Files\Rust Hover Preview\rust-hover-preview.exe");
        let service = connect().expect("the Task Scheduler answers");

        // SAFETY: `definition` is a fresh service task definition; `SetXmlText` parses the owned
        // BSTR document and does not retain it.
        let accepted = unsafe {
            let definition = service.NewTask(0).expect("a new definition");
            definition.SetXmlText(&BSTR::from(document(exe, r"DESKTOP\someone")))
        };

        assert!(
            accepted.is_ok(),
            "the service parses the document: {accepted:?}"
        );
    }

    /// CONTRACT: `decode_utf16` decodes UTF-16LE bytes with and without the `FF FE` BOM back to the
    /// original text.
    #[test]
    fn the_services_own_copy_of_a_task_is_utf16() {
        let text = document(Path::new(r"C:\app\app.exe"), "user");
        let units: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();

        let marked: Vec<u8> = [0xFF, 0xFE]
            .into_iter()
            .chain(units.iter().copied())
            .collect();

        assert_eq!(decode_utf16(&marked).as_deref(), Some(text.as_str()));
        assert_eq!(decode_utf16(&units).as_deref(), Some(text.as_str()));
    }
}
