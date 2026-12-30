//! Launch a viewer (f3d) whose window is never shown by the OS: `CreateProcessW` with a
//! `STARTUPINFO` carrying `SW_HIDE`, plus the pipe its loading report arrives on.
//!
//! WHY not `std::process::Command`: f3d's window is born visible and shown before `--position` is
//! applied (measured on 4.0.1: at 180 ms it stands at 0,0 — 300x300 client, 316x339 decorated, black
//! — and ~30 ms later moves to `--position`/`--resolution`), so only `SW_HIDE` in `STARTUPINFO`
//! keeps it off screen. Measured: no window is visible at birth, after the move to the parking
//! origin, or for the whole run; once this app shows it, the client has real content (sampled
//! `0x333333`, `0x323232`, `0x656566`, where a never-shown window's DC reads `0xFFFFFF`).
//! GOTCHA: `CommandExt::show_window` is unstable in this toolchain
//! (`windows_process_extensions_show_window`, issue #127544), so the first `ShowWindow` in that
//! window's life is `f3d_player::show_the_window`'s.
//!
//! CONTRACT: program and arguments come from the `Command` built by `f3d_player::launch` (from
//! `engine_processes::hidden_command`); creation flags are NOT read from it — `CreateProcessW` gets
//! `engine_processes::CREATE_NO_WINDOW` directly.
//!
//! The report pipe is the one non-NUL handle of this app's that the child is given:
//! `STARTF_USESTDHANDLES` names stdout = pipe write end and stdin/stderr = `NUL`; the pipe is the
//! only way f3d's loading marker reaches a reader other than the console (`f3d_load`).

use super::*;
use std::ffi::OsStr;
use std::os::windows::io::{AsRawHandle, FromRawHandle, OwnedHandle};
use windows::Win32::Foundation::{SetHandleInformation, BOOL, HANDLE_FLAGS, HANDLE_FLAG_INHERIT};
use windows::Win32::Security::SECURITY_ATTRIBUTES;
use windows::Win32::System::Pipes::CreatePipe;
use windows::Win32::System::Threading::{
    CreateProcessW, GetExitCodeProcess, PROCESS_CREATION_FLAGS, PROCESS_INFORMATION,
    STARTF_USESHOWWINDOW, STARTF_USESTDHANDLES, STARTUPINFOW,
};

/// `"` (UTF-16): wraps a quoted argument.
const QUOTE: u16 = b'"' as u16;
/// `\` (UTF-16): CRT escape char; runs are doubled before a quote or closing quote.
const BACKSLASH: u16 = b'\\' as u16;
/// Characters that force quoting (as do an empty argument or a quote; `quoted`).
const SPACE: u16 = b' ' as u16;
const TAB: u16 = b'\t' as u16;

/// A viewer begun by hand: owned process handle, its booked pid, and the read end of its report
/// pipe.
///
/// The process is an `OwnedHandle` (no `Child` can be built from `CreateProcessW`), so the handle is
/// closed exactly once when this struct drops (`src/ui/preview_window/video_playback.rs::PlayerProcess`).
pub(super) struct NeverShown {
    pub(super) process: OwnedHandle,
    pub(super) pid: u32,
    /// Report pipe read end; taken once (`take_the_report_stream`) and read until EOF by
    /// `f3d_load::drain_it`.
    pub(super) report: Option<std::fs::File>,
}

impl NeverShown {
    /// Poll whether the process ended (`WaitForSingleObject(handle, 0)`); anything other than
    /// `WAIT_OBJECT_0` (including `WAIT_FAILED`) returns `Ok(None)`. On exit, `GetExitCodeProcess` ->
    /// `ExitStatus::from_raw`, matching `Child::try_wait` without a `Child`.
    pub(super) fn try_wait(&self) -> std::io::Result<Option<std::process::ExitStatus>> {
        use std::os::windows::process::ExitStatusExt;

        let process = self.handle();
        if unsafe { WaitForSingleObject(process, 0) } != WAIT_OBJECT_0 {
            return Ok(None);
        }
        let mut code = 0u32;
        unsafe { GetExitCodeProcess(process, &mut code) }.map_err(a_win32_error)?;
        Ok(Some(std::process::ExitStatus::from_raw(code)))
    }

    /// Terminate with exit code 1 and return immediately (nothing waited on); takes `&self`, unlike
    /// `Child::kill`.
    pub(super) fn kill(&self) -> std::io::Result<()> {
        unsafe { TerminateProcess(self.handle(), 1) }.map_err(a_win32_error)
    }

    fn handle(&self) -> HANDLE {
        HANDLE(self.process.as_raw_handle())
    }
}

/// Map a Win32 error to the `io::Error` a `Child` call would return (`from_raw_os_error`).
fn a_win32_error(error: windows::core::Error) -> std::io::Error {
    std::io::Error::from_raw_os_error(error.code().0)
}

/// Begin `command` with `STARTUPINFO` hiding its window; returns the process, pid and read end of
/// the report pipe, or `None` if any setup step fails (see the module note).
///
/// `lpApplicationName` gets the program path (not a PATH-searched name: `Command` resolves it, and
/// `f3d_render::program` supplies one of three paths — configured `f3d_path`, a `find_program` hit,
/// or the `%ProgramFiles%` install; `src/formats/f3d_render.rs::program`), while the command line
/// also carries it as `argv[0]` for the viewer.
///
/// HANDLES: every handle created here is closed on error paths; on success `NUL` closes with its
/// `File` local, the pipe write end is closed right after `CreateProcessW`, the thread handle is
/// closed, and the process handle + pipe read end move into `NeverShown`.
/// GOTCHA: `bInheritHandles` is `TRUE`, so the child inherits every inheritable handle in this
/// process, not only the three named in `STARTUPINFO`; this call makes only `NUL` and the pipe write
/// end inheritable (the read end's inherit bit is cleared).
pub(super) fn spawn(command: &mut std::process::Command) -> Option<NeverShown> {
    let program = command.get_program();
    let application = wide(program);
    let mut line = a_command_line(program, command.get_args());

    // GOTCHA: Rust opens handles without `HANDLE_FLAG_INHERIT`; a handle named in `STARTUPINFO` that
    // the child cannot inherit is useless, so set the inherit bit by hand.
    let nul = std::fs::OpenOptions::new()
        .read(true)
        .write(true)
        .open("NUL")
        .ok()?;
    let nul_handle = HANDLE(nul.as_raw_handle());
    unsafe { SetHandleInformation(nul_handle, HANDLE_FLAG_INHERIT.0, HANDLE_FLAG_INHERIT) }.ok()?;

    let inheritable = SECURITY_ATTRIBUTES {
        nLength: std::mem::size_of::<SECURITY_ATTRIBUTES>() as u32,
        lpSecurityDescriptor: std::ptr::null_mut(),
        bInheritHandle: BOOL(1),
    };
    let mut read = HANDLE::default();
    let mut write = HANDLE::default();
    unsafe { CreatePipe(&mut read, &mut write, Some(&inheritable), 0) }.ok()?;
    // INVARIANT: only this app holds the read end (clear its inherit bit), or the parent's reader
    // would never see the pipe close. On failure close both ends.
    if unsafe { SetHandleInformation(read, HANDLE_FLAG_INHERIT.0, HANDLE_FLAGS(0)) }.is_err() {
        let _ = unsafe { CloseHandle(read) };
        let _ = unsafe { CloseHandle(write) };
        return None;
    }

    let startup = a_startup_info(nul_handle, write);
    let mut begun = PROCESS_INFORMATION::default();
    let started = unsafe {
        CreateProcessW(
            PCWSTR(application.as_ptr()),
            PWSTR(line.as_mut_ptr()),
            None,
            None,
            BOOL(1),
            // GOTCHA: hardcoded, NOT read from `command`; matches `engine_processes::CREATE_NO_WINDOW`,
            // which `engine_processes::hidden_command` sets on every engine launch (`f3d_player::launch`
            // starts from it).
            PROCESS_CREATION_FLAGS(engine_processes::CREATE_NO_WINDOW),
            None,
            PCWSTR::null(),
            &startup,
            &mut begun,
        )
    };
    // INVARIANT: close the write end on every path here; keeping it in this app would hold the pipe
    // open past the viewer and its reader would wait for a close that cannot come. `NUL` closes with
    // the function scope.
    let _ = unsafe { CloseHandle(write) };
    if started.is_err() {
        let _ = unsafe { CloseHandle(read) };
        return None;
    }
    // Thread handle closed: nothing waits on it, and it would leak otherwise.
    let _ = unsafe { CloseHandle(begun.hThread) };

    Some(NeverShown {
        // SAFETY: both handles are this call's, unclosed until now, and neither is closed again.
        process: unsafe { OwnedHandle::from_raw_handle(begun.hProcess.0) },
        pid: begun.dwProcessId,
        report: Some(unsafe { std::fs::File::from_raw_handle(read.0) }),
    })
}

/// Build the `STARTUPINFO` naming `wShowWindow = SW_HIDE` and the three std handles: stdin/stderr =
/// `NUL`, stdout = `report` pipe (`spawn`).
fn a_startup_info(nul: HANDLE, report: HANDLE) -> STARTUPINFOW {
    STARTUPINFOW {
        cb: std::mem::size_of::<STARTUPINFOW>() as u32,
        dwFlags: STARTF_USESHOWWINDOW | STARTF_USESTDHANDLES,
        wShowWindow: SW_HIDE.0 as u16,
        hStdInput: nul,
        hStdOutput: report,
        hStdError: nul,
        ..Default::default()
    }
}

/// NUL-terminated UTF-16 command line: `program` then each argument, separated by a space, each
/// quoted by `quoted`.
fn a_command_line<'a>(program: &'a OsStr, args: impl Iterator<Item = &'a OsStr>) -> Vec<u16> {
    let mut line: Vec<u16> = Vec::new();
    for argument in std::iter::once(program).chain(args) {
        if !line.is_empty() {
            line.push(SPACE);
        }
        line.extend(quoted(argument));
    }
    line.push(0);
    line
}

/// Quote one argument the way the Windows CRT parses a command line back.
///
/// CONTRACT: an empty argument, or one containing space/tab/quote, is wrapped in `"..."`; a run of
/// `n` backslashes before a `"` becomes `2n + 1` backslashes + `"`; a trailing run of `n` becomes
/// `2n`; anything else is emitted verbatim.
/// WHY: a model path with a space must reach f3d as one argv element; split in two it cannot open.
fn quoted(argument: &OsStr) -> Vec<u16> {
    let units: Vec<u16> = argument.encode_wide().collect();
    let plain = !units.is_empty()
        && !units
            .iter()
            .any(|unit| matches!(*unit, SPACE | TAB | QUOTE));
    if plain {
        return units;
    }

    let mut quoted: Vec<u16> = Vec::with_capacity(units.len() + 2);
    quoted.push(QUOTE);
    let mut backslashes = 0usize;
    for unit in units {
        match unit {
            QUOTE => {
                quoted.extend(std::iter::repeat_n(BACKSLASH, backslashes * 2 + 1));
                quoted.push(QUOTE);
                backslashes = 0;
            }
            BACKSLASH => backslashes += 1,
            unit => {
                quoted.extend(std::iter::repeat_n(BACKSLASH, backslashes));
                quoted.push(unit);
                backslashes = 0;
            }
        }
    }
    quoted.extend(std::iter::repeat_n(BACKSLASH, backslashes * 2));
    quoted.push(QUOTE);
    quoted
}

/// NUL-terminated UTF-16 for a Win32 wide-string argument.
fn wide(value: &OsStr) -> Vec<u16> {
    value.encode_wide().chain(Some(0)).collect()
}

/// Test stand-in process that ends with exit code 3: `%COMSPEC% /c exit 3` via
/// `engine_processes::hidden_command`.
#[cfg(test)]
pub(super) fn a_stand_in_process() -> std::process::Command {
    let shell = std::env::var_os("COMSPEC").expect("a machine has a command processor");
    let mut command = engine_processes::hidden_command(shell);
    command.args(["/c", "exit 3"]);
    command
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Decode a NUL-terminated UTF-16 command line for assertions.
    fn the_line(line: &[u16]) -> String {
        assert_eq!(line.last(), Some(&0), "a command line is a terminated one");
        String::from_utf16(&line[..line.len() - 1]).expect("the line is what was put in it")
    }

    fn the_line_of(program: &str, args: &[&str]) -> String {
        let args: Vec<&OsStr> = args.iter().map(|arg| OsStr::new(*arg)).collect();
        the_line(&a_command_line(OsStr::new(program), args.into_iter()))
    }

    /// CONTRACT (`quoted`): a path with a space, a quote, backslashes before a quote, or a trailing
    /// run survives the CRT command-line parse as one argument; the program is quoted like any arg.
    #[test]
    fn a_path_with_a_space_survives_the_command_line() {
        assert_eq!(
            the_line_of("f3d.exe", &["C:/models/a-model.stl"]),
            "f3d.exe C:/models/a-model.stl",
            "an argument that needs no quoting is itself"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["C:/my models/a-model.stl"]),
            "f3d.exe \"C:/my models/a-model.stl\"",
            "a space is what quotes an argument"
        );
        assert_eq!(
            the_line_of("C:/Program Files/f3d/f3d.exe", &[]),
            "\"C:/Program Files/f3d/f3d.exe\"",
            "and the program is an argument like any other"
        );
        assert_eq!(
            the_line_of("f3d.exe", &[""]),
            "f3d.exe \"\"",
            "an empty argument is a pair of quotes, not nothing"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["a\tb"]),
            "f3d.exe \"a\tb\"",
            "a tab is a space to the parser"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["a\"b"]),
            "f3d.exe \"a\\\"b\"",
            "a quote is escaped inside the quotes it forced"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["C:/my models/"]),
            "f3d.exe \"C:/my models/\"",
            "a trailing backslash inside quotes is the end of the path, not an escape"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["C:/my models/sub\\"]),
            "f3d.exe \"C:/my models/sub\\\\\"",
            "so a run of backslashes before the closing quote is doubled"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["a\\\"b"]),
            "f3d.exe \"a\\\\\\\"b\"",
            "and a run before a quote is doubled and one more, which is the quote escaped"
        );
        assert_eq!(
            the_line_of("f3d.exe", &["one", "two three", "four"]),
            "f3d.exe one \"two three\" four",
            "every argument is its own, in the order the launch asked for them"
        );
    }

    /// CONTRACT (`a_startup_info`): `cb` = `size_of::<STARTUPINFOW>()`, flags include
    /// `STARTF_USESHOWWINDOW` + `STARTF_USESTDHANDLES`, `wShowWindow = SW_HIDE`, stdout = report pipe,
    /// stdin/stderr = `NUL`.
    #[test]
    fn a_viewer_is_begun_hidden_and_told_which_handles_it_has() {
        let nul = HANDLE(0x1000 as *mut _);
        let report = HANDLE(0x2000 as *mut _);
        let startup = a_startup_info(nul, report);

        assert_eq!(
            startup.cb as usize,
            std::mem::size_of::<STARTUPINFOW>(),
            "the struct says its own size, which is how Windows reads it"
        );
        assert!(
            startup.dwFlags.contains(STARTF_USESHOWWINDOW),
            "the show state below is one the viewer is given"
        );
        assert!(
            startup.dwFlags.contains(STARTF_USESTDHANDLES),
            "and the handles below are the ones it is given"
        );
        assert_eq!(
            startup.wShowWindow, SW_HIDE.0 as u16,
            "hidden: the first time this window is on a screen is this app's own show"
        );
        assert_eq!(
            startup.hStdOutput, report,
            "the report is the pipe's write end"
        );
        assert_eq!(startup.hStdInput, nul, "stdin is the device nothing reads");
        assert_eq!(
            startup.hStdError, nul,
            "and stderr the same device, so a viewer's complaint is not a window"
        );
    }

    /// CONTRACT (`spawn`): the pipe's read end stays in this app and reaches EOF once the child exits
    /// (write end closed in `spawn`); `PlayerProcess::NeverShown`'s wait/exit questions are covered
    /// by `src/ui/preview_window/video_playback.rs::a_hand_begun_player_answers_the_questions_a_player_is_asked`.
    #[test]
    fn a_hand_begun_viewer_is_given_a_pipe_that_closes_with_it() {
        let mut command = a_stand_in_process();
        let mut begun = spawn(&mut command).expect("a stand-in process this app holds");

        let mut report = begun.report.take().expect("the report it was given");
        let mut bytes = Vec::new();
        assert_eq!(
            std::io::Read::read_to_end(&mut report, &mut bytes).expect("a pipe reads"),
            0,
            "the pipe closes with the viewer rather than being held open by this app"
        );
    }
}
