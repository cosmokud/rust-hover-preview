//! Persistence and reconciliation of the Windows startup entry: per-user `Run` value plus
//! `StartupApproved` flag, or a scheduled task at the highest run level (`src/app/task.rs`).
//!
//! Two mechanisms, one setting (`run_at_startup`). Unelevated: value `APP_NAME` under
//! `STARTUP_KEY` plus its enabled flag under `APPROVED_KEY`. Elevated (`run_as_administrator`
//! or the exe's `RUNASADMIN` compatibility mark): a scheduled task with a logon trigger at the
//! highest run level. A `Run` value is never elevated and never raises UAC, so an exe whose
//! compatibility flags ask for elevation starts nothing at all under a `Run` value.
//!
//! INVARIANT: the machine is the truth; `config.ini` (`run_at_startup`, `run_as_administrator`)
//! is written back to match the machine, never trusted over it. An entry disabled in Settings or
//! Task Manager (odd first byte of the `APPROVED_KEY` value, or a disabled task), removed by
//! another tool, or naming another copy reads as not starting.
//!
//! GOTCHA: this app installs per user and writes `HKEY_CURRENT_USER`; an elevated run answering
//! another account's UAC prompt gets that account's hive instead. When
//! `src/app/elevation.rs::runs_under_another_account` holds, writes are redirected into the
//! desktop account's `HKEY_USERS\<SID>` hive (`src/app/elevation.rs::desktop_user_sid`), the
//! only hive that account's logon reads.

use std::env;
use std::fs;
use std::path::Path;

use crate::app::elevation;
use crate::app::task::{self, Refused};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{CloseHandle, HANDLE, WAIT_OBJECT_0};
use windows::Win32::System::Registry::{
    RegCloseKey, RegCreateKeyExW, RegDeleteValueW, RegOpenKeyExW, RegQueryValueExW, RegSetValueExW,
    HKEY, HKEY_CURRENT_USER, HKEY_USERS, KEY_QUERY_VALUE, KEY_READ, KEY_SET_VALUE, REG_BINARY,
    REG_CREATE_KEY_DISPOSITION, REG_OPTION_NON_VOLATILE, REG_SAM_FLAGS, REG_SZ,
};
use windows::Win32::System::Threading::WaitForSingleObject;
use windows::Win32::UI::Shell::{
    ShellExecuteExW, SEE_MASK_NOASYNC, SEE_MASK_NOCLOSEPROCESS, SHELLEXECUTEINFOW,
};
use windows::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;

/// `Run` key path relative to the account hive; a logon reads startup commands from it.
const STARTUP_KEY: PCWSTR = w!(r"Software\Microsoft\Windows\CurrentVersion\Run");
/// Value name under `STARTUP_KEY` and `APPROVED_KEY`; fixed machine-facing identity (tray row,
/// logon, `reg query`).
const APP_NAME: PCWSTR = w!("RustHoverPreview");
/// Key holding whether the `Run` value is enabled; its value name is `APP_NAME`.
const APPROVED_KEY: PCWSTR =
    w!(r"Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run");
/// First byte of an `APPROVED_KEY` value is the enabled switch Windows / Task Manager flip:
/// even = a logon runs the entry, odd = disabled. Seen: `02` and `06` (on), `03` or `01` (off,
/// followed by the flip FILETIME), so parity holds across builds.
/// UNIT: 12-byte REG_BINARY, `02` + zeroed FILETIME, the shape this build's Task Manager writes.
const APPROVED_ENABLED: [u8; 12] = [2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
/// Key holding Properties -> Compatibility flags: one value per exe, named by full path, data is
/// space-separated words.
const COMPAT_LAYERS_KEY: PCWSTR =
    w!(r"Software\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers");

/// Result of a startup write; tray rows report non-settled variants through
/// `src/app/dialogs.rs::report_startup_failure` instead of a checkmark that flips back.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub(crate) enum Outcome {
    /// The machine holds what was asked for.
    #[default]
    Settled,
    /// Write failed or read-back disagreed. `held`: whether a working startup still stands on the
    /// machine (enabled `Run` entry, or a task that could not be removed).
    NotWritten { held: bool },
    /// Entry written into the desktop account's hive, not this process's; carries that account's
    /// SID.
    AnotherAccount(String),
    /// Elevated start needs the scheduled task, and registering it needs an elevated token this
    /// process lacks; nothing was written. Ordinary answer of an unelevated run when the exe is
    /// marked `RUNASADMIN` or `run_as_administrator` is on; caller hands the write to an elevated
    /// copy (`raise_to_elevation`, from `src/shell/tray/commands/toggles.rs`).
    NeedsElevation,
    /// Elevated start requested, machine refused the task for its own reason (policy, broken Task
    /// Scheduler, stopped service; `src/app/task.rs::Refused::NoWrite` or read-back mismatch).
    TaskRefused,
    /// The exe's `RUNASADMIN` compatibility mark did not follow the row. `on` = direction: a mark
    /// that could not be added leaves the logon elevated (task) but hand launches not; one that
    /// could not be removed leaves a `Run` value beside it that Windows starts nothing from.
    MarkRefused { on: bool },
    /// Ordinary `Run` value written, but the elevated scheduled task could not be deleted: a logon
    /// would start the app twice (unelevated from the value, elevated from the task). `Run as
    /// Administrator` off answers this when the token may write a value but not delete a task.
    TaskStayed,
}

impl Outcome {
    /// Whether the machine holds what was asked for; `AnotherAccount` counts as settled.
    pub(crate) fn settled(&self) -> bool {
        matches!(self, Outcome::Settled | Outcome::AnotherAccount(_))
    }
}

/// Which startup mechanism the machine holds for this copy; all tray startup rows derive from it.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub(crate) enum Started {
    /// Nothing at a logon starts this app.
    #[default]
    Nothing,
    /// `Run` value starts this copy unelevated (`entry_present && entry_enabled &&
    /// entry_is_this_copy`).
    Entry,
    /// Scheduled task starts this copy at the highest run level (`task_present && task_enabled &&
    /// task_elevated && task_is_this_copy`).
    Task,
    /// Something is present but starts nothing of this copy's: disabled value or task, task not at
    /// the highest run level, or entry/task naming another copy.
    NotRunning,
}

impl Started {
    /// Whether a logon starts this copy (`Entry` or `Task`).
    pub(crate) fn runs(&self) -> bool {
        matches!(self, Started::Entry | Started::Task)
    }
}

/// Snapshot of both mechanisms read from the machine. Cost: three registry value reads (entry
/// presence, `StartupApproved` flag, command line) plus one `task::facts()` read. Tray `System`
/// rows are drawn from one snapshot (`src/shell/tray/menus.rs`).
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub(crate) struct Machine {
    /// `Run` value presence and whether its `StartupApproved` flag allows it to run.
    pub entry_present: bool,
    pub entry_enabled: bool,
    /// The entry's command names this copy's exe (`entry_names_this_copy`).
    pub entry_is_this_copy: bool,
    /// Task present, enabled, at the highest run level, and naming this copy.
    pub task_present: bool,
    pub task_enabled: bool,
    pub task_elevated: bool,
    pub task_is_this_copy: bool,
}

impl Machine {
    /// Which mechanism, if either, starts this copy at a logon.
    /// ORDER: `Entry` is tested before `Task`; a valid entry hides a valid task.
    pub(crate) fn started(&self) -> Started {
        if self.entry_present && self.entry_enabled && self.entry_is_this_copy {
            Started::Entry
        } else if self.task_present
            && self.task_enabled
            && self.task_elevated
            && self.task_is_this_copy
        {
            Started::Task
        } else if self.entry_present || self.task_present {
            // Present but not starting this copy: disabled value, disabled or non-elevated task, or
            // another copy's path. Reported as `NotRunning`, not hidden.
            Started::NotRunning
        } else {
            Started::Nothing
        }
    }

    /// Whether a logon starts this copy elevated: equivalent to `started() == Started::Task`.
    pub(crate) fn elevates(&self) -> bool {
        self.started() == Started::Task
    }

    /// Whether this exe carries the `RUNASADMIN` compatibility mark (`entry_would_ask_for_elevation`).
    /// Windows honours the mark for hand launches (Start menu, shortcut, association) and raises the
    /// prompt; a `Run` value cannot satisfy it. Counts as `Run as Administrator` being on.
    pub(crate) fn compat_elevation(&self) -> bool {
        entry_would_ask_for_elevation()
    }
}

/// Command line written for the `Run` value: the exe path double-quoted (spaces stay one path).
/// GOTCHA: older builds wrote a bare path; `executable_of` reads both spellings.
fn command_line(path: &Path) -> String {
    format!("\"{}\"", path.display())
}

/// Enable startup for the running copy: `elevated_start_wanted` routes to `enable_the_task`,
/// otherwise write the `Run` value + enabled flag and remove any task. A refused write is
/// reported as an `Outcome` so the tray row cannot show a checkmark that flips back.
pub(crate) fn enable_startup() -> Outcome {
    let Ok(exe_path) = env::current_exe() else {
        return Outcome::NotWritten { held: false };
    };

    if elevated_start_wanted() {
        return enable_the_task(&exe_path);
    }

    write_the_entry_and_take_the_task_away(&exe_path)
}

/// Write the ordinary `Run` value, enable it, and remove the elevated task: the unelevated-login
/// state, without consulting `elevated_start_wanted`.
///
/// WHY: called by `Run as Administrator` off and the elevated helper's TurnOff with
/// `run_at_startup` on. `enable_startup` consults `elevated_start_wanted`, which reads the exe's
/// `RUNASADMIN` mark; a mark not yet removed (or not removable) would route back to the task this
/// call exists to remove.
///
/// CONTRACT: `TaskStayed` when `task::unregister` fails and `task::facts().present` is still
/// true (a logon would start the app twice); otherwise `AnotherAccount` or `Settled`.
pub(crate) fn settle_as_unelevated() -> Outcome {
    let Ok(exe_path) = env::current_exe() else {
        return Outcome::NotWritten { held: false };
    };

    let written = write_entry(&exe_path) && enable_approved();
    let held = is_entry_enabled_here();

    if !written || !held {
        return Outcome::NotWritten { held };
    }

    // A task this token may not delete still starts the app elevated beside the value just written:
    // the one state this row cannot leave behind.
    if task::unregister().is_err() && task::facts().present {
        return Outcome::TaskStayed;
    }

    if elevation::runs_under_another_account() {
        // Entry landed in the desktop account's hive, which the logon reads; this account's `Run` key
        // shows nothing.
        elevation::desktop_user_sid().map_or(Outcome::Settled, Outcome::AnotherAccount)
    } else {
        Outcome::Settled
    }
}

/// Unelevated half of `enable_startup`: write the `Run` value + enabled flag, then remove the
/// task best-effort (a removal the machine refuses does not fail the write).
fn write_the_entry_and_take_the_task_away(exe_path: &Path) -> Outcome {
    let written = write_entry(exe_path) && enable_approved();
    let held = is_entry_enabled_here();

    if !written || !held {
        return Outcome::NotWritten { held };
    }

    // Remove any task from an earlier answer: entry + task would start the app twice at a logon.
    // Best-effort; the value asked for is already in place.
    let _ = task::unregister();

    if elevation::runs_under_another_account() {
        // Entry landed in the desktop account's hive, which the logon reads; this account's `Run` key
        // shows nothing.
        elevation::desktop_user_sid().map_or(Outcome::Settled, Outcome::AnotherAccount)
    } else {
        Outcome::Settled
    }
}

/// Whether a logon should start the app elevated: `config.run_as_administrator` OR the exe's
/// `RUNASADMIN` mark (`entry_would_ask_for_elevation`).
/// WHY: the compatibility mark is the same request Windows honours for non-`Run` launches;
/// treating it as the row instead of warning about it keeps the row aligned with the task this
/// app registers.
fn elevated_start_wanted() -> bool {
    crate::CONFIG
        .lock()
        .map(|config| config.run_as_administrator)
        .unwrap_or(false)
        || entry_would_ask_for_elevation()
}

/// Register the highest-level logon task for this copy, delete the `Run` value + flag, verify
/// `task::facts().starts_this_copy`, then add the exe's `RUNASADMIN` mark.
/// ORDER: mark only after the `Run` value is gone; a `Run` value under that mark starts nothing.
fn enable_the_task(exe_path: &Path) -> Outcome {
    let user = elevation::desktop_user_name();
    let Some(user) = user else {
        // No Shell to name the desktop account: a task registered for the wrong account is read by no
        // logon; report nothing held.
        return Outcome::NotWritten { held: false };
    };

    match task::register(exe_path, &user) {
        Ok(()) => {
            // Task and `Run` value are alternatives; remove the value + flag so a logon cannot start two
            // copies. A registry this token may not write does not fail the task write.
            delete_entry();
            delete_approved();

            let held = task::facts().starts_this_copy(exe_path);

            if !held {
                // Do not add the mark over a task the machine does not read back as this copy's: neither
                // mechanism would start anything.
                return Outcome::TaskRefused;
            }

            // The other half: the exe's compatibility mark, which every hand launch (double-click,
            // shortcut, association, Start -> Run) goes through; the task covers the logon only.
            // XREF: `write_compat_elevation`.
            match write_compat_elevation(exe_path) {
                true => Outcome::Settled,
                false => Outcome::MarkRefused { on: true },
            }
        }
        Err(Refused::NeedsElevation) => Outcome::NeedsElevation,
        Err(Refused::NoWrite) => Outcome::TaskRefused,
    }
}

/// Remove both mechanisms: `Run` value + `StartupApproved` flag, and the scheduled task.
/// The exe's `RUNASADMIN` mark is untouched: it belongs to `run_as_administrator` and is removed
/// only by that row / `honour_the_configuration`.
pub(crate) fn disable_startup() -> Outcome {
    delete_entry();
    delete_approved();

    // A task this token may not delete still starts the app; reported as held rather than left to
    // be discovered at the next logon.
    let task_gone = task::unregister().is_ok() || !task::facts().present;

    let held = is_entry_enabled_here() || !task_gone;

    match held {
        true => Outcome::NotWritten { held: true },
        false => Outcome::Settled,
    }
}

/// Whether the machine starts this copy at a logon: `machine().started().runs()`.
/// CONTRACT: reads the machine, never config; disabled value/task, removed entry, or another
/// copy's path all answer false.
pub(crate) fn is_startup_enabled() -> bool {
    machine().started().runs()
}

/// Read both mechanisms from the machine into one `Machine` snapshot.
pub(crate) fn machine() -> Machine {
    let exe = env::current_exe().ok();
    let facts = task::facts();

    Machine {
        entry_present: is_entry_present(),
        entry_enabled: is_entry_enabled(),
        entry_is_this_copy: entry_names_this_copy(),
        task_present: facts.present,
        task_enabled: facts.enabled,
        task_elevated: facts.elevated,
        task_is_this_copy: exe
            .as_deref()
            .is_some_and(|exe| facts.starts_this_copy(exe)),
    }
}

/// `Run` value present AND enabled; used by the startup write read-backs.
fn is_entry_enabled_here() -> bool {
    is_entry_present() && is_entry_enabled()
}

/// Whether the `Run` value exists at all, regardless of its enabled flag.
pub(crate) fn is_entry_present() -> bool {
    let Some(key) = open_startup(KEY_QUERY_VALUE) else {
        return false;
    };

    // SAFETY: handle from `open_startup`; queries value presence only.
    let present = unsafe { RegQueryValueExW(key, APP_NAME, None, None, None, None) }.is_ok();
    // SAFETY: handle created by `open_startup`, closed here only.
    unsafe {
        let _ = RegCloseKey(key);
    }

    present
}

/// Whether Windows may run the `Run` entry: reads the first byte of the `APPROVED_KEY` value.
/// CONTRACT: missing key/value or failed read -> true (no flag = not disabled); present flag ->
/// even byte enabled, odd disabled (`APPROVED_ENABLED`).
/// GOTCHA: only one of two facts a `Run` entry needs; the exe must also lack `RUNASADMIN`
/// (`entry_would_ask_for_elevation`).
pub(crate) fn is_entry_enabled() -> bool {
    let Some(key) = open_approved(KEY_QUERY_VALUE) else {
        // No `StartupApproved` key/value: fresh entry, nobody disabled it.
        return true;
    };

    let mut buffer = [0u8; 16];
    let mut size = buffer.len() as u32;
    // SAFETY: 16-byte buffer offered; `size` is the in/out byte count.
    let status = unsafe {
        RegQueryValueExW(
            key,
            APP_NAME,
            None,
            None,
            Some(buffer.as_mut_ptr()),
            Some(&mut size),
        )
    };
    // SAFETY: handle created by `open_approved`, closed here only.
    unsafe {
        let _ = RegCloseKey(key);
    }

    if status.is_ok() && size >= 1 {
        // Even first byte = enabled, odd = disabled (`APPROVED_ENABLED`).
        buffer[0].is_multiple_of(2)
    } else {
        // Unreadable flag is not a disable: fall back to presence, consistent with a machine where
        // `StartupApproved` is unreadable to this token.
        true
    }
}

/// Whether the running exe carries the `RUNASADMIN` compatibility mark (Properties ->
/// Compatibility, or set by this app).
/// GOTCHA: a `Run` value is never elevated and never prompts UAC, so an exe with this mark under a
/// `Run` value starts nothing at a logon. This app can remove the mark
/// (`remove_compat_elevation`); `src/shell/tray/menus.rs` reads this to pick the startup row
/// label.
pub(crate) fn entry_would_ask_for_elevation() -> bool {
    env::current_exe().is_ok_and(|exe| file_asks_for_elevation(&exe))
}

/// Whether one exe's compatibility layer value contains the `RUNASADMIN` word (any case).
fn file_asks_for_elevation(path: &Path) -> bool {
    compat_layers_value(path).is_some_and(|layers| {
        layers
            .split_whitespace()
            .any(|word| word.eq_ignore_ascii_case("RUNASADMIN"))
    })
}

/// Compatibility layer words for one exe, or `None` when no value exists.
fn compat_layers_value(path: &Path) -> Option<String> {
    // Single hive door for read and write: both go through `open_layers`, so a redirected elevated
    // run reads the desktop account's hive, the same key `write_compat_elevation` wrote.
    let hkey = open_layers(KEY_QUERY_VALUE)?;

    let layers = read_layers(hkey, path);

    // SAFETY: handle created by `open_layers`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    layers
}

/// Layer value under `AppCompatFlags\Layers` for one exe.
/// CONTRACT: value name is the exe path exactly as the Compatibility tab wrote it; no
/// case-variant retry (the tab never creates two entries differing only by case).
fn read_layers(hkey: HKEY, path: &Path) -> Option<String> {
    let name = layers_value_name(path);

    let mut size: u32 = 0;
    // SAFETY: writes size into a local; no data buffer offered yet.
    let sized = unsafe {
        RegQueryValueExW(
            hkey,
            PCWSTR(name.as_ptr()),
            None,
            None,
            None,
            Some(&mut size),
        )
    }
    .is_ok()
        && size >= 2;

    if !sized {
        return None;
    }

    let mut buffer = vec![0u8; size as usize];
    // SAFETY: buffer of `size` bytes offered; `size` receives the bytes read.
    let read = unsafe {
        RegQueryValueExW(
            hkey,
            PCWSTR(name.as_ptr()),
            None,
            None,
            Some(buffer.as_mut_ptr()),
            Some(&mut size),
        )
    }
    .is_ok();

    read.then(|| decode_string(&buffer[..size.min(buffer.len() as u32) as usize]))
}

/// Remove the `RUNASADMIN` word from a layer value, preserving all other layers verbatim.
/// CONTRACT: `None` = no layers left, so the caller deletes the value (an empty layer or bare
/// `~` names no layer Windows understands).
fn layers_without_the_mark(layers: &str) -> Option<String> {
    let words: Vec<&str> = layers.split_whitespace().collect();

    // `~` is the list separator, not a layer; preserved when layers remain (`~ WIN8RTM` is what the
    // Properties tab writes) and dropped when none remain.
    let separator = words.first().is_some_and(|word| *word == "~");
    let kept: Vec<&str> = words
        .into_iter()
        .filter(|word| *word != "~")
        .filter(|word| !word.eq_ignore_ascii_case("RUNASADMIN"))
        .collect();

    if kept.is_empty() {
        return None;
    }

    Some(match separator {
        true => format!("~ {}", kept.join(" ")),
        false => kept.join(" "),
    })
}

/// Add the `RUNASADMIN` word to a layer value, preserving existing layers.
/// CONTRACT: result starts with `~ `; no layers yields `~ RUNASADMIN`; an existing mark is
/// removed first so the word appears once.
fn layers_with_the_mark(layers: Option<&str>) -> String {
    let mut words: Vec<&str> = layers
        .unwrap_or_default()
        .split_whitespace()
        .filter(|word| *word != "~")
        .filter(|word| !word.eq_ignore_ascii_case("RUNASADMIN"))
        .collect();

    words.push("RUNASADMIN");

    format!("~ {}", words.join(" "))
}

/// Registry value name for a layer entry: exe path as UTF-16 plus NUL terminator.
fn layers_value_name(path: &Path) -> Vec<u16> {
    path.as_os_str()
        .to_string_lossy()
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect()
}

/// Remove the `RUNASADMIN` mark from this exe's layer value (`Run as Administrator` off).
/// WHY: Windows starts no `Run` value whose exe asks for elevation, so the mark must go with the
/// row or a logon starts nothing. Only the `RUNASADMIN` word is removed; other layers (compat
/// mode, DPI fixes, `HIGHDPIAWARE`) stay; a value with nothing left is deleted.
/// CONTRACT: returns whether the mark is absent afterwards (`!file_asks_for_elevation`),
/// verified against the machine, not the write result. Hive follows `open_layers` (desktop
/// account when redirected, see `src/app/elevation.rs`).
fn remove_compat_elevation(path: &Path) -> bool {
    // Verify against the machine, not the write: an unopenable or unreadable key must not read as
    // "no mark" while the mark is still present. Read first through the same hive as the write.
    if !file_asks_for_elevation(path) {
        return true;
    }

    let Some(hkey) = open_layers(KEY_QUERY_VALUE | KEY_SET_VALUE) else {
        return false;
    };

    let Some(layers) = read_layers(hkey, path) else {
        // SAFETY: handle created by `open_layers`, closed here only.
        unsafe {
            let _ = RegCloseKey(hkey);
        }
        return false;
    };

    let kept = layers_without_the_mark(&layers);

    let name = layers_value_name(path);

    let status = match &kept {
        // SAFETY: app's own value name in a key opened here, deleted here.
        None => unsafe { RegDeleteValueW(hkey, PCWSTR(name.as_ptr())) },
        Some(kept) => {
            let written: Vec<u16> = kept.encode_utf16().chain(std::iter::once(0)).collect();
            // SAFETY: UTF-16 NUL-terminated buffer lives through the call.
            unsafe {
                RegSetValueExW(
                    hkey,
                    PCWSTR(name.as_ptr()),
                    0,
                    REG_SZ,
                    Some(written.align_to::<u8>().1),
                )
            }
        }
    };

    // SAFETY: handle created by `open_layers`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    status.is_ok() && !file_asks_for_elevation(path)
}

/// Add the `RUNASADMIN` mark to this exe's layer value (`Run as Administrator` on).
/// WHY: the task covers the logon only; a hand launch (double-click, shortcut, association,
/// Start -> Run) begins the exe itself, and the compatibility mark is the only thing Windows
/// reads then.
/// ORDER: only added where the `Run` value is not the active mechanism (`Started::Entry` false);
/// a `Run` value under this mark starts nothing (`enable_the_task` writes it after the value is
/// gone).
/// CONTRACT: returns whether the mark is present afterwards. Hive follows `open_layers`.
fn write_compat_elevation(path: &Path) -> bool {
    let Some(hkey) = create_layers() else {
        return false;
    };

    let marked = layers_with_the_mark(read_layers(hkey, path).as_deref());
    let name = layers_value_name(path);
    let written: Vec<u16> = marked.encode_utf16().chain(std::iter::once(0)).collect();

    // SAFETY: app's own value for this exe in a key opened here; UTF-16 buffer with NUL.
    let status = unsafe {
        RegSetValueExW(
            hkey,
            PCWSTR(name.as_ptr()),
            0,
            REG_SZ,
            Some(written.align_to::<u8>().1),
        )
    };

    // SAFETY: handle created by `create_layers`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    status.is_ok() && file_asks_for_elevation(path)
}

/// Write this copy's quoted command line into the `Run` value, creating the key if missing.
/// WHY create: `RegOpenKeyExW` fails on a `Run` key another tool removed, which would look like a
/// switch that never stays on.
fn write_entry(path: &Path) -> bool {
    // REG_SZ counted string includes its NUL terminator; a missing terminator reads back trailing
    // registry bytes.
    let wide: Vec<u16> = command_line(path)
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    let Some(hkey) = create_startup() else {
        return false;
    };

    // SAFETY: UTF-16 NUL-terminated value buffer; key created by `create_startup`, closed here.
    let status =
        unsafe { RegSetValueExW(hkey, APP_NAME, 0, REG_SZ, Some(wide.align_to::<u8>().1)) };
    // SAFETY: handle created by `create_startup`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    status.is_ok()
}

/// Write `APPROVED_ENABLED` so an entry switched off in Task Manager / Settings runs again.
fn enable_approved() -> bool {
    let Some(hkey) = create_approved() else {
        return false;
    };

    // SAFETY: `APPROVED_ENABLED` is the 12-byte binary shape; key created by `create_approved`.
    let status = unsafe { RegSetValueExW(hkey, APP_NAME, 0, REG_BINARY, Some(&APPROVED_ENABLED)) };
    // SAFETY: handle created by `create_approved`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    status.is_ok()
}

fn delete_entry() {
    let Some(hkey) = open_startup(KEY_SET_VALUE | KEY_QUERY_VALUE) else {
        return;
    };

    // SAFETY: app's own value name in a key opened here; handle closed here.
    unsafe {
        let _ = RegDeleteValueW(hkey, APP_NAME);
        let _ = RegCloseKey(hkey);
    }
}

fn delete_approved() {
    let Some(hkey) = open_approved(KEY_SET_VALUE | KEY_QUERY_VALUE) else {
        return;
    };

    // SAFETY: app's own value in a key opened here; closed here.
    unsafe {
        let _ = RegDeleteValueW(hkey, APP_NAME);
        let _ = RegCloseKey(hkey);
    }
}

/// SID of the desktop account whose `HKEY_USERS` hive writes are redirected to.
/// CONTRACT: `None` unless `elevation::runs_under_another_account()` and `desktop_user_sid()`
/// yields a SID whose `HKEY_USERS\<SID>` key opens for read (an unloaded hive cannot be written).
/// `None` falls back to `HKEY_CURRENT_USER`; writes are read back before believed.
fn redirected_hive() -> Option<String> {
    if !elevation::runs_under_another_account() {
        return None;
    }

    let sid = elevation::desktop_user_sid()?;

    // `HKEY_USERS\<SID>` must open: an account with no loaded hive has no key to create subkeys
    // under. Probe handle closed at once; the write opens its own.
    let reachable = open_user_key(&sid, KEY_READ)?;
    // SAFETY: handle created by `open_user_key`, closed here only.
    unsafe {
        let _ = RegCloseKey(reachable);
    }

    Some(sid)
}

/// `Run` subkey under `HKEY_USERS\<SID>`, or `None` for `HKEY_CURRENT_USER`.
/// GOTCHA: literal path mirrors `STARTUP_KEY` (a `PCWSTR`, not reusable in `format!`); keep in
/// sync.
fn startup_subkey() -> Option<String> {
    let sid = redirected_hive()?;
    Some(format!(
        "{sid}\\Software\\Microsoft\\Windows\\CurrentVersion\\Run"
    ))
}

/// `StartupApproved\Run` subkey under `HKEY_USERS\<SID>` (mirrors `APPROVED_KEY`).
fn approved_subkey() -> Option<String> {
    let sid = redirected_hive()?;
    Some(format!(
        "{sid}\\Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\StartupApproved\\Run"
    ))
}

/// `AppCompatFlags\Layers` subkey under `HKEY_USERS\<SID>` (mirrors `COMPAT_LAYERS_KEY`); the
/// desktop account's hive is the one a launch of the exe is judged by.
fn compat_layers_subkey() -> Option<String> {
    let sid = redirected_hive()?;
    Some(format!(
        "{sid}\\Software\\Microsoft\\Windows NT\\CurrentVersion\\AppCompatFlags\\Layers"
    ))
}

/// Open the compatibility layers key for `access` (redirected hive or own).
fn open_layers(access: REG_SAM_FLAGS) -> Option<HKEY> {
    match compat_layers_subkey() {
        Some(subkey) => open_user_key(&subkey, access),
        None => open_own_key(COMPAT_LAYERS_KEY, access),
    }
}

/// Open or create the compatibility layers key; a machine that never had a compatibility flag
/// set has no key yet.
fn create_layers() -> Option<HKEY> {
    let access = KEY_SET_VALUE | KEY_QUERY_VALUE;

    match compat_layers_subkey() {
        Some(subkey) => create_user_key(&subkey, access),
        None => create_own_key(COMPAT_LAYERS_KEY, access),
    }
}

/// Open the `Run` key for `access` (redirected hive or own).
fn open_startup(access: REG_SAM_FLAGS) -> Option<HKEY> {
    match startup_subkey() {
        Some(subkey) => open_user_key(&subkey, access),
        None => open_own_key(STARTUP_KEY, access),
    }
}

/// Open or create the `Run` key.
fn create_startup() -> Option<HKEY> {
    let access = KEY_SET_VALUE | KEY_QUERY_VALUE;

    match startup_subkey() {
        Some(subkey) => create_user_key(&subkey, access),
        None => create_own_key(STARTUP_KEY, access),
    }
}

fn open_approved(access: REG_SAM_FLAGS) -> Option<HKEY> {
    match approved_subkey() {
        Some(subkey) => open_user_key(&subkey, access),
        None => open_own_key(APPROVED_KEY, access),
    }
}

fn create_approved() -> Option<HKEY> {
    let access = KEY_SET_VALUE | KEY_QUERY_VALUE;

    match approved_subkey() {
        Some(subkey) => create_user_key(&subkey, access),
        None => create_own_key(APPROVED_KEY, access),
    }
}

/// Open a subkey of `HKEY_CURRENT_USER` for `access`.
fn open_own_key(subkey: PCWSTR, access: REG_SAM_FLAGS) -> Option<HKEY> {
    let mut hkey = HKEY::default();
    // SAFETY: handle written into a local; caller closes it.
    let opened = unsafe { RegOpenKeyExW(HKEY_CURRENT_USER, subkey, 0, access, &mut hkey) };
    opened.ok().ok()?;
    Some(hkey)
}

/// Open or create a subkey of `HKEY_CURRENT_USER`; used because `RegOpenKeyExW` fails on a `Run`
/// key another tool removed.
fn create_own_key(subkey: PCWSTR, access: REG_SAM_FLAGS) -> Option<HKEY> {
    let mut hkey = HKEY::default();
    let mut disposition = REG_CREATE_KEY_DISPOSITION::default();
    // SAFETY: handle into a local (caller closes); `disposition` is an optional out-param given a
    // real target.
    let status = unsafe {
        RegCreateKeyExW(
            HKEY_CURRENT_USER,
            subkey,
            0,
            PCWSTR::null(),
            REG_OPTION_NON_VOLATILE,
            access,
            None,
            &mut hkey,
            Some(&mut disposition),
        )
    };
    status.ok().ok()?;
    Some(hkey)
}

/// Open a subkey of `HKEY_USERS` for `access`.
fn open_user_key(subkey: &str, access: REG_SAM_FLAGS) -> Option<HKEY> {
    let wide: Vec<u16> = subkey.encode_utf16().chain(std::iter::once(0)).collect();

    let mut hkey = HKEY::default();
    // SAFETY: handle written into a local; caller closes it.
    let opened = unsafe { RegOpenKeyExW(HKEY_USERS, PCWSTR(wide.as_ptr()), 0, access, &mut hkey) };
    opened.ok().ok()?;
    Some(hkey)
}

/// Open or create a subkey of `HKEY_USERS`.
fn create_user_key(subkey: &str, access: REG_SAM_FLAGS) -> Option<HKEY> {
    let wide: Vec<u16> = subkey.encode_utf16().chain(std::iter::once(0)).collect();

    let mut hkey = HKEY::default();
    let mut disposition = REG_CREATE_KEY_DISPOSITION::default();
    // SAFETY: as in `create_own_key`.
    let status = unsafe {
        RegCreateKeyExW(
            HKEY_USERS,
            PCWSTR(wide.as_ptr()),
            0,
            PCWSTR::null(),
            REG_OPTION_NON_VOLATILE,
            access,
            None,
            &mut hkey,
            Some(&mut disposition),
        )
    };
    status.ok().ok()?;
    Some(hkey)
}

/// The `Run` value's text as read back from the registry.
/// WHY read bytes regardless of type: a `REG_SZ` value is registry data, judged as text rather
/// than trusted by its advertised type.
fn registered_command() -> Option<String> {
    let hkey = open_startup(KEY_READ)?;

    // Two calls: size first, then bytes (standard registry string read).
    let mut size: u32 = 0;
    let sized = unsafe { RegQueryValueExW(hkey, APP_NAME, None, None, None, Some(&mut size)) }.is_ok()
        // Minimum REG_SZ is its 2-byte NUL; shorter values name no executable.
        && size >= 2;

    let command = if sized {
        let mut buffer = vec![0u8; size as usize];
        let read = unsafe {
            RegQueryValueExW(
                hkey,
                APP_NAME,
                None,
                None,
                Some(buffer.as_mut_ptr()),
                Some(&mut size),
            )
        }
        .is_ok();

        read.then(|| decode_string(&buffer[..size.min(buffer.len() as u32) as usize]))
    } else {
        None
    };

    // SAFETY: handle created by `open_startup`, closed here only.
    unsafe {
        let _ = RegCloseKey(hkey);
    }

    command
}

/// Decode a counted UTF-16LE registry string, stopping at the first NUL code unit.
/// CONTRACT: odd trailing byte ignored (no panic); invalid UTF-16 replaced (`from_utf16_lossy`).
fn decode_string(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .take_while(|unit| *unit != 0)
        .collect();

    String::from_utf16_lossy(&units)
}

/// Extract the executable from a `Run` command line.
/// CONTRACT: leading `"` -> text up to the next `"`; otherwise first whitespace-separated token;
/// surrounding whitespace trimmed; arguments after the exe ignored.
fn executable_of(command: &str) -> &str {
    let trimmed = command.trim();

    match trimmed.strip_prefix('"') {
        Some(quoted) => quoted.split('"').next().unwrap_or(quoted),
        None => trimmed.split_whitespace().next().unwrap_or(trimmed),
    }
}

/// Whether two path spellings name one file.
/// ORDER: `plain_path` (strips `\\?\`) + ASCII case-insensitive compare first; then
/// `fs::canonicalize` on both (settles short names and junctions). Unresolvable path -> false (a
/// deleted copy is not this one).
fn same_path(registered: &str, running: &Path) -> bool {
    let left = crate::paths::plain_path(Path::new(registered.trim()));
    let right = crate::paths::plain_path(running);

    if left.eq_ignore_ascii_case(&right) {
        return true;
    }

    match (fs::canonicalize(&left), fs::canonicalize(&right)) {
        (Ok(left), Ok(right)) => {
            crate::paths::plain_path(&left).eq_ignore_ascii_case(&crate::paths::plain_path(&right))
        }
        _ => false,
    }
}

/// Whether the registered `Run` command starts this running copy (`registered_command` +
/// `executable_of` + `same_path`).
fn entry_names_this_copy() -> bool {
    let (Some(command), Ok(exe_path)) = (registered_command(), env::current_exe()) else {
        return false;
    };

    same_path(executable_of(&command), &exe_path)
}

/// Repair a `Run` entry present on the machine but not starting this running copy; returns
/// whether the rewrite settled.
/// Only acts on `Started::NotRunning` with no task present and an entry present, delegating to
/// `enable_startup().settled()` (which routes to `enable_the_task` when `elevated_start_wanted`).
/// No entry present -> false: creating startup from nothing belongs to `honour_the_configuration`.
/// GOTCHA: an entry naming this copy but disabled is rewritten as the plain quoted exe path,
/// dropping any extra user arguments.
pub fn repair_startup_entry() -> bool {
    // Absent entry/task is not recreated here: user choice, answered by `honour_the_configuration`.
    let held = machine();

    if !matches!(held.started(), Started::NotRunning) {
        return false;
    }

    // Only the `Run` entry road is repaired here: task present (enabled, disabled or another copy's)
    // -> false (`honour_the_configuration` re-registers a disabled task). Entry present, no task ->
    // `enable_startup` rewrites / re-enables it.
    match (held.task_present, held.entry_present) {
        (true, _) => false,
        (false, true) => enable_startup().settled(),
        (false, false) => false,
    }
}

/// Reconcile the machine's startup state with `config.ini` (`run_at_startup`,
/// `run_as_administrator`); returns whether a write was made.
/// CONTRACT: `run_at_startup=true` is an instruction: repairs a removed entry, disabled
/// value/task, or an entry naming another copy via `enable_startup`. `run_at_startup=false`
/// writes no startup mechanism (mark sync below still runs). Also syncs the exe's `RUNASADMIN`
/// mark to `run_as_administrator` (add only when missing and the `Run` value is not the active
/// mechanism; remove when present) and writes the machine's actual state back into config
/// (skipped on `NeedsElevation` so the user's elevated choice is not erased).
/// ORDER: runs at startup (`src/main.rs::sync_startup_setting`) and on every tray menu open
/// (`src/shell/tray/menus.rs`); the returned bool is the "startup entry written" trace step.
pub fn honour_the_configuration() -> bool {
    let (wanted, wants_elevation) = crate::CONFIG
        .lock()
        .map(|config| (config.run_at_startup, config.run_as_administrator))
        .unwrap_or((false, false));

    let before = machine();

    // The exe's `RUNASADMIN` mark follows `config.run_as_administrator` in both directions, but is
    // only added when missing and only removed when present: this runs on every tray menu open too.
    // GOTCHA: never add the mark while the `Run` value is the active mechanism (`Started::Entry`):
    // Windows starts no `Run` value under that mark, and this unelevated pass cannot replace the
    // value with the task. `enable_the_task` writes the mark once the value is gone.
    if let Ok(exe) = env::current_exe() {
        let marked = file_asks_for_elevation(&exe);
        let entry_is_the_mechanism = before.started() == Started::Entry;

        match (wants_elevation, marked) {
            (true, false) if !entry_is_the_mechanism => {
                let _ = write_compat_elevation(&exe);
            }
            (false, true) => {
                let _ = remove_compat_elevation(&exe);
            }
            _ => {}
        }
    }

    // Machine state vs request: entry with unelevated wanted, or task with elevation wanted, is
    // already settled; anything else (nothing, disabled, other copy) needs the write.
    let settled = !wanted
        || match (before.started(), wants_elevation) {
            // A task beside the entry starts the app twice at a logon; an entry is settled only alone.
            (Started::Entry, false) => !before.task_present,
            (Started::Task, true) => true,
            // Both mechanisms present or neither usable: not settled; the write below chooses the mechanism
            // by whether elevation is wanted.
            _ => false,
        };

    let outcome = match settled {
        true => Outcome::Settled,
        // A present task of this copy that was switched off is re-registered by `enable_startup` ->
        // `task::register` (replaces the definition and enables it).
        false => enable_startup(),
    };

    // A write this token could not make is not a refusal: `NeedsElevation` leaves config untouched
    // so the user's requested elevated start is not erased each time the row is read on a copy that
    // cannot act on it. The row label already says the machine will not do it
    // (`src/shell/tray/menus.rs`).
    let written = outcome.settled() && !settled;

    if !matches!(outcome, Outcome::NeedsElevation) {
        // Write the machine's actual state back into config; never argue with the machine: `true` only
        // where the machine now holds it, refused writes become `false`.
        let held = machine();
        let running = held.started().runs();
        // `run_as_administrator` is effective where a logon starts elevated OR the exe mark asks for
        // elevation on every launch: one row, two roads.
        let elevated = held.elevates() || held.compat_elevation();

        if let Ok(mut config) = crate::CONFIG.lock() {
            if config.run_at_startup != running || config.run_as_administrator != elevated {
                config.run_at_startup = running;
                config.run_as_administrator = elevated;
                config.save();
            }
        }
    }

    written
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_entry_is_read_as_the_executable_it_names() {
        // Unquoted path: first token.
        assert_eq!(
            executable_of(r"C:\apps\rust-hover-preview\rust-hover-preview.exe"),
            r"C:\apps\rust-hover-preview\rust-hover-preview.exe"
        );
        // Quoted path: quotes are not part of the name.
        assert_eq!(
            executable_of(r#""C:\Program Files\Rust Hover Preview\app.exe""#),
            r"C:\Program Files\Rust Hover Preview\app.exe"
        );
        // Arguments after the exe are ignored.
        assert_eq!(
            executable_of(r#""C:\apps\app.exe" --silent"#),
            r"C:\apps\app.exe"
        );
        assert_eq!(
            executable_of(r"C:\apps\app.exe --silent"),
            r"C:\apps\app.exe"
        );
        // Surrounding whitespace trimmed.
        assert_eq!(executable_of("  C:\\apps\\app.exe  "), r"C:\apps\app.exe");
        // Empty value or empty quotes name nothing.
        assert_eq!(executable_of(""), "");
        assert_eq!(executable_of(r#""""#), "");
    }

    #[test]
    fn a_written_command_line_is_the_path_and_nothing_else() {
        // This app writes the path in quotes so a folder with spaces stays one path to `CreateProcess`;
        // `executable_of` reads it back identically.
        let written = command_line(Path::new(r"C:\Program Files\Rust Hover Preview\app.exe"));

        assert_eq!(written, r#""C:\Program Files\Rust Hover Preview\app.exe""#);
        assert_eq!(
            executable_of(&written),
            r"C:\Program Files\Rust Hover Preview\app.exe"
        );
    }

    /// CONTRACT of `layers_without_the_mark`: removes only the `RUNASADMIN` word, keeps user layers
    /// verbatim, and returns `None` when nothing remains (no empty layer written).
    #[test]
    fn only_the_one_word_is_taken_off_a_layer_value() {
        // Value that was only the mark -> `None` (value deleted), including stray separator.
        assert_eq!(layers_without_the_mark("RUNASADMIN"), None);
        assert_eq!(layers_without_the_mark("~ RUNASADMIN"), None);
        assert_eq!(layers_without_the_mark("RUNASADMIN ~"), None);

        // User layers beside the mark are preserved; only the mark word is removed.
        assert_eq!(
            layers_without_the_mark("~ RUNASADMIN HIGHDPIAWARE").as_deref(),
            Some("~ HIGHDPIAWARE")
        );
        assert_eq!(
            layers_without_the_mark("~ WIN8RTM runasadmin").as_deref(),
            Some("~ WIN8RTM")
        );
        // Value without the mark is returned unchanged.
        assert_eq!(
            layers_without_the_mark("~ WIN8RTM").as_deref(),
            Some("~ WIN8RTM")
        );
        // Prefix match is not the mark: the word is compared whole.
        assert_eq!(
            layers_without_the_mark("~ RUNASADMINISTRATOR").as_deref(),
            Some("~ RUNASADMINISTRATOR"),
            "the word is compared whole"
        );
    }

    /// CONTRACT of `layers_with_the_mark`: writes `~`, existing layers, then `RUNASADMIN`; no layers
    /// yields `~ RUNASADMIN`; an existing mark is not duplicated.
    #[test]
    fn the_mark_is_added_to_the_layers_a_file_already_carries() {
        assert_eq!(layers_with_the_mark(None), "~ RUNASADMIN");
        assert_eq!(layers_with_the_mark(Some("")), "~ RUNASADMIN");
        assert_eq!(layers_with_the_mark(Some("~")), "~ RUNASADMIN");
        assert_eq!(
            layers_with_the_mark(Some("~ WIN8RTM")),
            "~ WIN8RTM RUNASADMIN"
        );
        // Already marked: not duplicated; mark moves to the end.
        assert_eq!(
            layers_with_the_mark(Some("~ runasadmin HIGHDPIAWARE")),
            "~ HIGHDPIAWARE RUNASADMIN"
        );
    }

    /// Round-trip contract: add then remove the mark preserves every user layer; `None` when no user
    /// layer existed.
    #[test]
    fn the_mark_goes_on_and_comes_off_without_taking_the_users_layers_with_it() {
        for layers in [
            None,
            Some(""),
            Some("~"),
            Some("~ WIN8RTM"),
            Some("HIGHDPIAWARE"),
        ] {
            let marked = layers_with_the_mark(layers);
            assert!(
                marked
                    .split_whitespace()
                    .any(|word| word.eq_ignore_ascii_case("RUNASADMIN")),
                "the mark is in the value it wrote: {marked}"
            );

            let bare = layers
                .unwrap_or_default()
                .split_whitespace()
                .filter(|word| *word != "~")
                .collect::<Vec<_>>()
                .join(" ");

            assert_eq!(
                layers_without_the_mark(&marked),
                (!bare.is_empty()).then(|| format!("~ {bare}")),
                "the layers it started with, and nothing else: {marked}"
            );
        }
    }

    #[test]
    fn the_administrator_mark_on_the_executable_is_read_from_its_own_layer_value() {
        // The word is found in any position and case; a value without it (or with a prefix-only word)
        // is not the mark.
        let asks = |value: &str| {
            value
                .split_whitespace()
                .any(|word| word.eq_ignore_ascii_case("RUNASADMIN"))
        };

        assert!(asks("~ RUNASADMIN"));
        assert!(asks("~ WIN8RTM runasadmin"));
        assert!(!asks("~ WIN8RTM"));
        assert!(!asks(""));
        assert!(!asks("~ RUNASADMINISTRATOR"));
    }

    #[test]
    fn one_path_in_another_spelling_is_this_path() {
        let running = Path::new(r"C:\apps\rust-hover-preview\rust-hover-preview.exe");

        // Canonical spelling written by this app.
        assert!(same_path(
            r"C:\apps\rust-hover-preview\rust-hover-preview.exe",
            running
        ));
        // Case-insensitive compare.
        assert!(same_path(
            r"C:\Apps\Rust-Hover-Preview\Rust-Hover-Preview.EXE",
            running
        ));
        // Verbatim `\\?\` prefix names the same file; `plain_path` strips it.
        assert!(same_path(
            r"\\?\C:\apps\rust-hover-preview\rust-hover-preview.exe",
            running
        ));
        // Surrounding whitespace trimmed from the value.
        assert!(same_path(
            "  C:\\apps\\rust-hover-preview\\rust-hover-preview.exe  ",
            running
        ));
    }

    #[test]
    fn another_copy_of_the_app_is_not_this_copy() {
        let running = Path::new(r"C:\apps\rust-hover-preview\rust-hover-preview.exe");

        // Other folder / other version: the case this check exists for.
        assert!(!same_path(r"C:\downloads\rust-hover-preview.exe", running));
        // Non-existent path is not this copy; `fs::canonicalize` fails -> false, so it is replaced.
        assert!(!same_path(
            r"C:\apps\rust-hover-preview-0.3.6\app.exe",
            running
        ));
        // Empty value names nothing.
        assert!(!same_path("", running));
    }

    #[test]
    fn a_counted_string_is_read_up_to_its_terminator() {
        let counted = |text: &str| -> Vec<u8> {
            text.encode_utf16()
                .chain(std::iter::once(0))
                .flat_map(u16::to_le_bytes)
                .collect()
        };

        assert_eq!(
            decode_string(&counted(r"C:\apps\app.exe")),
            r"C:\apps\app.exe"
        );
        // Bytes after the NUL terminator are ignored.
        assert_eq!(decode_string(&counted("app.exe")), "app.exe");
        // Terminator only -> empty string.
        assert_eq!(decode_string(&counted("")), "");
        // Odd trailing byte ignored.
        assert_eq!(decode_string(&[0x41, 0x00, 0x42]), "A");
    }

    #[test]
    fn the_flag_windows_keeps_beside_an_entry_is_read_the_way_the_shell_writes_it() {
        // Shapes Windows 10/11 write: enabled = even first byte (`02`, `06`), disabled = odd (`03`,
        // `01`); `APPROVED_ENABLED[0]` is the enabled shape.
        let on = |byte: u8| byte.is_multiple_of(2);

        assert!(on(APPROVED_ENABLED[0]));
        assert!(on(2));
        assert!(on(6));
        assert!(!on(3));
        assert!(!on(1));
    }
}

// ------------------------------------------------------------- the elevated helper

/// Command-line switch marking an elevated helper launch: runs one write from
/// `raise_to_elevation` and exits; never a tray or viewer.
/// XREF: `src/app/detach.rs::startup_mode`, `src/main.rs` (`apply_for_the_helper`).
pub(crate) const ELEVATE_SWITCH: &str = "--apply-elevated-start";

/// Write the elevated helper is told to make (the word after the switch).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Applied {
    /// Apply an elevated start for the helper's own exe (`enable_startup`: task + `RUNASADMIN`
    /// mark).
    TurnOn,
    /// Turn off the elevated start for the helper's own exe: clears the mark, then writes the `Run`
    /// entry if `run_at_startup` (`settle_as_unelevated`) or removes startup entirely
    /// (`disable_startup`).
    TurnOff,
}

impl Applied {
    /// Wire word for the switch argument; round-trips with `Applied::of`.
    pub(crate) fn word(self) -> &'static str {
        match self {
            Applied::TurnOn => "on",
            Applied::TurnOff => "off",
        }
    }

    /// Parse the word after `ELEVATE_SWITCH`; unknown -> `None` (launch refused by
    /// `src/app/detach.rs::startup_mode`).
    pub(crate) fn of(word: &str) -> Option<Self> {
        match word {
            "on" => Some(Applied::TurnOn),
            "off" => Some(Applied::TurnOff),
            _ => None,
        }
    }
}

/// Start the registered task now, returning whether `task::run_now` succeeded.
/// WHY: the record a logon runs also starts the elevated copy right after the row is turned on,
/// so the elevated tray is what the next logon will start. Caller ends the old process
/// (`src/shell/tray/commands/toggles.rs::hand_over_to_the_successor`).
pub(crate) fn start_the_task() -> bool {
    task::run_now().is_ok()
}

/// Start a fresh copy of this exe as the desktop user via `hand_off::start_a_copy`; returns
/// whether it started.
/// WHY: mirror of `start_the_task` for turning `Run as Administrator` off; a tray left standing
/// as administrator would need a manual restart before the row means anything.
/// CONTRACT: ignores `elevate_hand_offs`; always uses the desktop Shell token.
pub(crate) fn start_through_the_entry() -> bool {
    let Ok(exe) = env::current_exe() else {
        return false;
    };

    // Desktop token regardless of `elevate_hand_offs`: that setting is for programs handed off to
    // the user; this restarts the app itself unelevated (row being turned off).
    crate::app::hand_off::start_a_copy(&crate::paths::plain_path(&exe))
}

/// Re-export of `task::facts` for callers that read task state after a helper exits.
pub(crate) use task::facts as task_facts;

/// Remove the `RUNASADMIN` mark from the running exe; returns whether it is gone.
/// WHY separate from startup writes: the mark can be set from the exe's Properties ->
/// Compatibility tab and must be clearable by unchecking the row, or nothing starts from a `Run`
/// value. Callers: `src/shell/tray/commands/toggles.rs::toggle_run_as_administrator`.
pub(crate) fn clear_compat_elevation() -> bool {
    env::current_exe().is_ok_and(|exe| remove_compat_elevation(&exe))
}

/// Add the `RUNASADMIN` mark to the running exe; returns whether it is present afterwards.
/// Caller: `Run as Administrator` on with `Run at Startup` off and no entry on the machine
/// (`src/shell/tray/commands/toggles.rs::toggle_run_as_administrator`).
pub(crate) fn set_compat_elevation() -> bool {
    env::current_exe().is_ok_and(|exe| write_compat_elevation(&exe))
}

/// Whether the running exe currently carries the `RUNASADMIN` mark (`file_asks_for_elevation`).
pub(crate) fn compat_elevation_is_set() -> bool {
    env::current_exe().is_ok_and(|exe| file_asks_for_elevation(&exe))
}

/// Launch an elevated copy of this exe via Shell `runas` with `ELEVATE_SWITCH` + `apply.word()`.
/// Returns the handle of the started helper (`Elevated::Started`) or `Elevated::Refused` when
/// the UAC prompt was declined or nothing started.
/// CONTRACT: the helper reports nothing back; its process exit is the only signal. Caller reads
/// the machine for the result (`wait_for_the_helper`, then
/// `src/shell/tray/commands/toggles.rs::what_the_machine_holds`).
pub(crate) fn raise_to_elevation(apply: Applied) -> Elevated {
    let Ok(exe) = env::current_exe() else {
        return Elevated::Refused;
    };

    let file = wide(&crate::paths::plain_path(&exe));
    let parameters = wide(&format!("\"{ELEVATE_SWITCH}\" {}", apply.word()));
    let verb = wide("runas");

    let mut info = SHELLEXECUTEINFOW {
        cbSize: std::mem::size_of::<SHELLEXECUTEINFOW>() as u32,
        // `SEE_MASK_NOCLOSEPROCESS` gives `hProcess` for `wait_for_the_helper`; `SEE_MASK_NOASYNC` keeps
        // the launch on this thread before the wait. `ShellExecuteEx` (not `ShellExecute`) is required
        // for the process handle.
        fMask: SEE_MASK_NOCLOSEPROCESS | SEE_MASK_NOASYNC,
        lpVerb: PCWSTR(verb.as_ptr()),
        lpFile: PCWSTR(file.as_ptr()),
        lpParameters: PCWSTR(parameters.as_ptr()),
        nShow: SW_SHOWNORMAL.0,
        ..Default::default()
    };

    // SAFETY: verb/file/parameters are this frame's buffers outliving the call; `info` is owned here.
    if unsafe { ShellExecuteExW(&mut info) }.is_err() {
        return Elevated::Refused;
    }

    // Shell started the copy without a process handle: return `Started(None)` so the caller polls
    // the machine instead of waiting on an invalid handle.
    Elevated::Started((!info.hProcess.is_invalid()).then_some(info.hProcess))
}

/// What `ShellExecuteExW(runas)` returned for the elevated helper launch.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Elevated {
    /// Helper began; `Some(handle)` where the Shell returned a process handle to wait on, `None`
    /// otherwise.
    Started(Option<HANDLE>),
    /// UAC prompt declined, or the Shell started nothing.
    Refused,
}

/// Wait for the elevated helper process to exit and close its handle; true iff it exited within
/// `DEADLINE`.
/// WHY wait (not poll): the helper exits the moment its one write is done, so the wait ends
/// early; polling to a deadline froze the tray for the full timeout on a refused write.
/// CONTRACT: `false` means still running at the deadline; the process is left running (never
/// terminated). The handle is always closed here.
pub(crate) fn wait_for_the_helper(helper: HANDLE) -> bool {
    /// Ceiling for a machine under a scanner's thumb, not an expectation: normally the wait ends
    /// with process exit. UNIT: `Duration::from_secs(30)`, passed to `WaitForSingleObject` as
    /// milliseconds.
    const DEADLINE: std::time::Duration = std::time::Duration::from_secs(30);

    // SAFETY: handle returned by `ShellExecuteExW`, owned here; not used elsewhere.
    let exited =
        unsafe { WaitForSingleObject(helper, DEADLINE.as_millis() as u32) } == WAIT_OBJECT_0;

    // SAFETY: same handle, closed exactly once.
    unsafe {
        let _ = CloseHandle(helper);
    }

    exited
}

/// Parse the helper's `Applied` request from its args: find an arg equal to `ELEVATE_SWITCH`,
/// take the next arg as its wire word; missing/unknown -> `None`.
pub(crate) fn helper_request(
    args: impl IntoIterator<Item = std::ffi::OsString>,
) -> Option<Applied> {
    let mut args = args.into_iter();

    while let Some(arg) = args.next() {
        if arg.to_str() == Some(ELEVATE_SWITCH) {
            let word = args.next()?;
            return Applied::of(word.to_str()?);
        }
    }

    None
}

/// Do the elevated helper's one write and return whether the machine holds the asked-for state.
/// Caller: `src/main.rs` after `src/app/detach.rs::startup_mode` returns `Startup::Elevated`.
/// CONTRACT: `outcome.settled() && mark direction matches`; the helper then exits, reporting
/// nothing.
pub(crate) fn apply_for_the_helper(apply: Applied) -> bool {
    let Ok(exe) = env::current_exe() else {
        return false;
    };

    // ORDER: mark removed first when turning off (a still-present mark would make
    // `elevated_start_wanted` route an unelevated write back to the task); mark added by the write
    // itself when turning on (`enable_the_task`, after the task and after the `Run` value is gone).
    if apply == Applied::TurnOff {
        let _ = remove_compat_elevation(&exe);
    }

    // `run_at_startup` governs the logon: still on -> write the ordinary entry instead of nothing
    // (`settle_as_unelevated`); off -> remove startup entirely (`disable_startup`).
    let wanted = crate::CONFIG
        .lock()
        .map(|config| config.run_at_startup)
        .unwrap_or(false);

    let outcome = match (apply, wanted) {
        (Applied::TurnOn, _) => enable_startup(),
        // Off with `run_at_startup` on: row semantics, not the file's -- write the ordinary entry and
        // remove the task even though the mark was just cleared (no re-read).
        (Applied::TurnOff, true) => settle_as_unelevated(),
        (Applied::TurnOff, false) => disable_startup(),
    };

    // Mark check mirrors the direction just applied: on -> mark present; off -> mark absent.
    // Verified on the machine, so a refused registry write counts as half in place.
    let marked = match apply {
        Applied::TurnOn => file_asks_for_elevation(&exe),
        Applied::TurnOff => !file_asks_for_elevation(&exe),
    };

    outcome.settled() && marked
}

/// Encode a string as NUL-terminated UTF-16 for Win32 / Shell calls.
fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}
