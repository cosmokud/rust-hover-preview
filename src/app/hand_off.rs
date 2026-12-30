//! Hand-offs: the programs this app starts for the user (not preview engines), and the token they
//! get on an elevated run.
//!
//! A child inherits its parent's token; an elevated token is an administrator's. A hand-off started
//! directly while this app is elevated would therefore run as administrator with no prompt: a
//! browser, an editor, a media player, an archive tool, `winget` (installing into the
//! administrator's profile rather than this user's), and an update's installer. That is not what
//! `Open in Default App` or the other open rows mean.
//!
//! The token handed over is the Shell's own: `explorer.exe` (`GetShellWindow`) is the desk's process
//! and runs with the desktop user's ordinary token. Duplicated with `DuplicateTokenEx`, it starts
//! the child as the desktop user (`as_the_desktop_user`). A path or URL is not a program, so it is
//! handed to `explorer.exe` itself (`open_as_the_desktop_user`): the Shell's `ShellExecute` resolves
//! it with the same desktop token, whether the existing Explorer performs it or a second instance
//! forwards the path to it.
//!
//! GOTCHA (measured): `Shell.Application` is not that road on this platform — it is registered with
//! an in-process server (`shell32.dll`) and no `LocalServer32`, so `CoCreateInstance` with
//! `CLSCTX_LOCAL_SERVER` answers `REGDB_E_CLASSNOTREG` (`0x80040154`) and a hand-off through it
//! silently never happens; an in-process object would run with this process's token anyway.
//!
//! Setting: `elevate_hand_offs` (`System -> Elevate Hand-Offs (Warning)`, default `false` in
//! `src/config/config/defaults.rs::DEFAULT_ELEVATE_HAND_OFFS`). `through_the_shell()` is `false` on
//! an unelevated run, so `open`/`run` use this process's own token. Elevated + off: `through_the_shell()`
//! is true and hand-offs use the desktop user's Shell token. Elevated + on: hand-offs inherit this
//! process's administrator token. `start_a_copy` always de-elevates regardless of the setting.
//!
//! Preview engines are not hand-offs and keep this process's token: `mpv`, `ffplay`, LibreOffice,
//! the CLI office converters (ONLYOFFICE Document Builder, `WordCraft`, `GridCraft`, `DeckCraft`),
//! ImageMagick, `calibre`, `PeaZip` and `f3d` are started to be looked at, not used. The window is
//! composited into the hover; an injected hook DLL, pipes and a job object are involved — those
//! crossings need both processes at one integrity level (an injected DLL cannot load across
//! integrity levels, and a duplicated-token starter would have to carry the pipes, job and hook
//! along). Engines are therefore started by `src/app/engine_processes.rs::hidden_command` and its
//! wrappers with this process's token. What is de-elevated is what leaves this app's hands for the
//! user's.

use std::os::windows::process::CommandExt;

use windows::core::{PCWSTR, PWSTR};
use windows::Win32::Foundation::{CloseHandle, HANDLE};
use windows::Win32::Security::{
    DuplicateTokenEx, SecurityImpersonation, TokenPrimary, TOKEN_ALL_ACCESS, TOKEN_DUPLICATE,
    TOKEN_QUERY,
};
use windows::Win32::System::Threading::{
    CreateProcessWithTokenW, OpenProcess, OpenProcessToken, LOGON_WITH_PROFILE,
    PROCESS_CREATION_FLAGS, PROCESS_INFORMATION, PROCESS_QUERY_LIMITED_INFORMATION, STARTUPINFOW,
};
use windows::Win32::UI::Shell::{
    ShellExecuteExW, SEE_MASK_ASYNCOK, SEE_MASK_HMONITOR, SHELLEXECUTEINFOW,
};
use windows::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;

/// Whether a hand-off must be started with the desktop user's Shell token.
///
/// True iff `elevation::is_elevated()` and `elevate_hand_offs` is false (the default): an
/// unelevated run has nothing to de-elevate, and the setting on asks to inherit this process's
/// token. `is_elevated()` is cached in a `OnceLock`; `CONFIG` is read through its mutex, no file
/// I/O. GOTCHA: a poisoned `CONFIG` lock maps to `false` (`elevate_hand_offs` off), so an elevated
/// run keeps de-elevating.
pub(crate) fn through_the_shell() -> bool {
    if !crate::app::elevation::is_elevated() {
        return false;
    }

    !crate::CONFIG
        .lock()
        .map(|config| config.elevate_hand_offs)
        .unwrap_or(false)
}

/// Open `file` (path or URL) with the Shell's `open` verb; returns `false` if the Shell call fails.
///
/// If `through_the_shell()` holds, delegates to `open_as_the_desktop_user` and drops `monitor`: the
/// Shell-mediated open takes no display hint (a window on the wrong display can be moved by hand; an
/// administrator's browser cannot be de-elevated after launch). Otherwise uses `ShellExecuteExW`
/// with `SEE_MASK_ASYNCOK`, plus `SEE_MASK_HMONITOR`/`hMonitor` when `monitor` is `Some`.
/// UNIT: `monitor` is an `HMONITOR` cast to `isize`
/// (`src/ui/preview_window/pin_walk.rs::open_path_with_default_app` passes
/// `MonitorFromWindow(...).0`); `nShow` is `SW_SHOWNORMAL`. GOTCHA: `SEE_MASK_ASYNCOK` means the
/// call does not wait for the launched program or return its process handle.
pub(crate) fn open(file: &str, monitor: Option<isize>) -> bool {
    if through_the_shell() {
        return open_as_the_desktop_user(file);
    }

    let file = wide(file);
    let verb = wide("open");

    let mut info = SHELLEXECUTEINFOW {
        cbSize: std::mem::size_of::<SHELLEXECUTEINFOW>() as u32,
        fMask: SEE_MASK_ASYNCOK
            | match monitor {
                Some(_) => SEE_MASK_HMONITOR,
                None => 0,
            },
        lpVerb: PCWSTR(verb.as_ptr()),
        lpFile: PCWSTR(file.as_ptr()),
        nShow: SW_SHOWNORMAL.0,
        ..Default::default()
    };

    if let Some(monitor) = monitor {
        info.Anonymous.hMonitor = HANDLE(monitor as *mut core::ffi::c_void);
    }

    // SAFETY: `verb`/`file` are NUL-terminated buffers owned by this frame; `monitor` is a caller
    // `HMONITOR` value cast into the union field, not memory this function owns or frees.
    unsafe { ShellExecuteExW(&mut info) }.is_ok()
}

/// Start `program` with the raw command-line suffix `arguments`; uses the desktop user's token
/// when `through_the_shell()` holds, otherwise spawns it hidden (`hidden_command`,
/// `CREATE_NO_WINDOW`). Returns whether the start call succeeded; no wait/tracking.
///
/// CONTRACT: `arguments` is appended verbatim (`raw_arg` on the direct path; inside a quoted command
/// line on the token path), so any path with spaces must already be quoted. Callers: update
/// installer `"/S /R"` (`src/app/updates.rs::run_installer`), and `winget`'s `cmd.exe /c "<script>"`
/// (`src/app/winget.rs::run`, Shell-token path only).
pub(crate) fn run(program: &str, arguments: &str) -> bool {
    if through_the_shell() {
        return as_the_desktop_user(program, &format!("\"{program}\" {arguments}"));
    }

    crate::app::engine_processes::hidden_command(program)
        .raw_arg(arguments)
        .spawn()
        .is_ok()
}

/// Start a fresh copy of this app (`exe`) as the desktop user; used when a tray replaces itself
/// after an elevated-start row is turned off (`src/app/startup.rs::start_through_the_entry`).
///
/// Ignores `elevate_hand_offs` on purpose: the row is turning an administrator's token off, so a
/// restart that came back elevated would leave the tray in the state the row just stopped asking
/// for. Tries `as_the_desktop_user` with the quoted exe, then falls back to `explorer.exe <exe>`.
pub(crate) fn start_a_copy(exe: &str) -> bool {
    if as_the_desktop_user(exe, &format!("\"{exe}\"")) {
        return true;
    }

    // Token duplication failed — e.g. the Shell process cannot be opened, or the token cannot be
    // duplicated/used. Fallback: spawn `explorer.exe <exe>`; a second Explorer forwards the path to
    // the running instance, which starts the copy with the desktop token.
    let explorer = explorer_path();
    crate::app::engine_processes::hidden_command(&explorer)
        .arg(exe)
        .spawn()
        .is_ok()
}

/// Open `file` (path/URL) as the desktop user by handing it to `explorer.exe` as its argument; the
/// Shell resolves it with the user's own associations and programs.
///
/// A path is not a program, so it is not started as one: the Shell is started with the path (the
/// same shape as `Start -> Run`). First tries `as_the_desktop_user` on `explorer.exe` with the
/// quoted path; on failure falls back to spawning `explorer.exe <file>` with this process's token —
/// the running Explorer still performs the open with its own desktop token.
fn open_as_the_desktop_user(file: &str) -> bool {
    let explorer = explorer_path();

    if as_the_desktop_user(&explorer, &format!("\"{explorer}\" \"{file}\"")) {
        return true;
    }

    // Token duplication failed: the spawned explorer.exe uses this process's token, but the
    // already-running Explorer receives the path and performs the open with the desktop token.
    crate::app::engine_processes::hidden_command(&explorer)
        .arg(file)
        .spawn()
        .is_ok()
}

/// Start `program` with `command_line` as the desktop user: open the Shell process, duplicate its
/// primary token, call `CreateProcessWithTokenW` with `LOGON_WITH_PROFILE`, and close all handles.
///
/// `command_line` is the full quoted command line (`"program" args`). `CreateProcessWithTokenW`
/// requires `SeImpersonatePrivilege` (present on an elevated administrator token; ordinary tokens
/// typically lack it). Returns `false` on any failure so callers can fall back (token cannot be
/// duplicated, process cannot start); the child's handles are closed and nothing is waited on.
fn as_the_desktop_user(program: &str, command_line: &str) -> bool {
    let Some(shell) = crate::app::elevation::shell_process_id() else {
        return false;
    };

    // SAFETY: every handle opened below is closed on every path, the UTF-16 buffers outlive the
    // call (the command line is mutable because the callee may modify it), and the
    // STARTUPINFO/PROCESS_INFORMATION structs are locals.
    unsafe {
        let Ok(process) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, shell) else {
            return false;
        };

        let mut token = HANDLE::default();
        let opened = OpenProcessToken(process, TOKEN_DUPLICATE | TOKEN_QUERY, &mut token);
        // SAFETY: the handle `OpenProcess` made and nothing else holds.
        let _ = CloseHandle(process);

        if opened.is_err() {
            return false;
        }

        let mut primary = HANDLE::default();
        let duplicated = DuplicateTokenEx(
            token,
            TOKEN_ALL_ACCESS,
            None,
            SecurityImpersonation,
            TokenPrimary,
            &mut primary,
        );
        // SAFETY: the handle `OpenProcessToken` made and nothing else holds.
        let _ = CloseHandle(token);

        if duplicated.is_err() {
            return false;
        }

        let program = wide(program);
        let mut command_line = wide(command_line);
        let startup = STARTUPINFOW {
            cb: std::mem::size_of::<STARTUPINFOW>() as u32,
            ..Default::default()
        };
        let mut info = PROCESS_INFORMATION::default();

        let started = CreateProcessWithTokenW(
            primary,
            LOGON_WITH_PROFILE,
            PCWSTR(program.as_ptr()),
            PWSTR(command_line.as_mut_ptr()),
            PROCESS_CREATION_FLAGS(0),
            None,
            PCWSTR::null(),
            &startup,
            &mut info,
        );

        // SAFETY: the duplicated token handle this call made; the new process does not keep it.
        let _ = CloseHandle(primary);

        if started.is_err() {
            return false;
        }

        // SAFETY: the two handles `CreateProcessWithTokenW` answered with; nothing waits on them —
        // the copy is the desktop user's process, not a child whose exit this app needs.
        let _ = CloseHandle(info.hThread);
        let _ = CloseHandle(info.hProcess);

        true
    }
}

/// Path to `explorer.exe`: `%SystemRoot%\explorer.exe` (falls back to the standard Windows
/// directory when `SystemRoot` is unset), converted lossily to UTF-8 `String`.
fn explorer_path() -> String {
    std::env::var_os("SystemRoot")
        .map(std::path::PathBuf::from)
        .unwrap_or_else(|| std::path::PathBuf::from(r"C:\Windows"))
        .join("explorer.exe")
        .to_string_lossy()
        .into_owned()
}

/// Encode `text` as NUL-terminated UTF-16 code units (`Vec<u16>`) for Win32 wide-string APIs.
fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// An unelevated run never asks the Shell to start hand-offs, so `through_the_shell()` is
    /// `false` there regardless of `elevate_hand_offs`.
    #[test]
    fn an_ordinary_run_hands_nothing_to_the_shell() {
        // No elevated token exists to de-elevate, so the ordinary road keeps this process's token
        // and the monitor hint (`SEE_MASK_HMONITOR`) regardless of the setting.
        if !crate::app::elevation::is_elevated() {
            assert!(
                !through_the_shell(),
                "an unelevated app never asks the Shell to start its children"
            );
        }
    }

    #[test]
    fn a_path_the_shell_is_handed_is_utf16_terminated() {
        // A path with a space, as the Shell receives it (backslash-separated).
        let path = String::from("C:")
            + &char::from(92).to_string()
            + "a b"
            + &char::from(92).to_string()
            + "c.exe";
        let wide = wide(&path);

        assert_eq!(wide.last(), Some(&0));
        assert_eq!(String::from_utf16_lossy(&wide[..wide.len() - 1]), path);
    }

    /// `explorer_path` derives from `%SystemRoot%` and ends in an existing `explorer.exe` on this
    /// machine.
    #[test]
    fn the_shell_is_the_one_the_machine_names() {
        let explorer = explorer_path();

        assert!(
            explorer.to_ascii_lowercase().ends_with("explorer.exe"),
            "the Shell is `explorer.exe`, not `{explorer}`"
        );
        assert!(
            std::path::Path::new(&explorer).is_file(),
            "the Shell named by the machine is a file: {explorer}"
        );
    }
}
