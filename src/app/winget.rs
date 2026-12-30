//! `winget` engine installs for the `Components -> Install` rows
//! (`src/shell/tray/submenus.rs::append_install_menu`).
//!
//! INVARIANT: installs run unelevated with the desktop user's token. `winget` writes shims to
//! `%LOCALAPPDATA%\Microsoft\WinGet\Links` and packages under
//! `%LOCALAPPDATA%\Microsoft\WinGet\Packages`; an elevated run would install for the
//! administrator token and leave this user's rows missing. On an elevated run
//! `crate::app::hand_off::through_the_shell()` routes the start through the Shell token
//! (`src/app/hand_off.rs::run`); otherwise `Command::new(comspec)` + `CREATE_NEW_CONSOLE`. A UAC
//! prompt from a package's own installer is the installer's, not this app's.
//!
//! ORDER: `install` spawns one worker thread (`started`) and returns; the menu/tray thread never
//! waits. The worker posts `WM_TRAY_INSTALL_FINISHED` (`WM_USER + 2`,
//! `src/shell/tray/ids.rs`) via `src/shell/tray/event_loop.rs::note_install_finished`; the tray
//! handler calls `settle` to clear `IN_FLIGHT`.
//!
//! Visible install: `run` writes a batch script (`script`) to
//! `%TEMP%\rust-hover-preview-winget-{id}.cmd` and starts it in a new console
//! (`CREATE_NEW_CONSOLE`) so the user watches `winget` run. On `if errorlevel 1` the script runs
//! `winget source update` (stale-index fix from the README) and retries the same install once,
//! then writes `%ERRORLEVEL%` to `%TEMP%\rust-hover-preview-winget-{id}.rc`. Output capture was
//! rejected: failures are the one time an install matters, and a failed `winget` prints why.
//! GOTCHA: the batch text is duplicated in `packaging/nsis/installer.nsi::EnginesInstallStart`
//! (same paths, flags, retry, rc redirect); keep both texts in sync —
//! `tests::the_script_carries_the_package_both_installs_and_where_the_code_is_left` pins the
//! Rust text's package, attempts, source, and rc lines.
//!
//! PATH: `started` calls `refresh_path()` before `codecs::refresh()`, because `winget` adds its
//! `Links` folder to the user `Path` and broadcasts the change, but an already-running process
//! does not see it; without the re-read the just-installed engine reads as missing.

use crate::app::dialogs;
use crate::formats::codecs::{self, Row};
use once_cell::sync::Lazy;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::Mutex;
use std::time::Duration;
use windows::core::PCWSTR;
use windows::Win32::System::Registry::{
    RegCloseKey, RegEnumValueW, RegOpenKeyExW, RegQueryValueExW, HKEY, HKEY_CURRENT_USER,
    HKEY_LOCAL_MACHINE, KEY_READ, REG_EXPAND_SZ,
};

/// `CREATE_NEW_CONSOLE` (0x10): gives the script a console window of its own even though this
/// GUI process has none. Opposite of `CREATE_NO_WINDOW` in
/// `src/app/engine_processes.rs::hidden_command`; other spawn sites set flags themselves.
const CREATE_NEW_CONSOLE: u32 = 0x0000_0010;

/// Poll interval `run` waits between looks for the `.rc` exit-code file. UNIT: ms.
/// The visible console is the progress display; this only notices a file appear.
const POLL: Duration = Duration::from_millis(250);

/// Registry keys `refresh_path` reads: machine environment first, then the user's. `%var%`
/// expansion looks names up in machine values first, then user values, then this process's
/// environment; composed `PATH` is machine `Path` + `;` + user `Path`.
const MACHINE_ENVIRONMENT: &str = r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment";
const USER_ENVIRONMENT: &str = "Environment";

/// Package id of the install in flight (`None` when idle). Read via `in_flight` by
/// `src/shell/tray/submenus.rs::{append_install_menu, install_row, install_engine}` to label the
/// busy row (`tray.installing`), gray out every Install row, and reject clicks; set by `install`,
/// cleared by `settle`.
static IN_FLIGHT: Lazy<Mutex<Option<&'static str>>> = Lazy::new(|| Mutex::new(None));

/// Package id being installed right now, or `None`; `Components -> Install` rows
/// (`src/shell/tray/submenus.rs::append_install_menu`) label and gray out all rows while `Some`.
pub(crate) fn in_flight() -> Option<&'static str> {
    IN_FLIGHT.lock().ok().and_then(|slot| *slot)
}

/// Clear the install slot (`IN_FLIGHT = None`); called on the tray thread in
/// `src/shell/tray/event_loop.rs` when `WM_TRAY_INSTALL_FINISHED` arrives from the worker.
pub(crate) fn settle() {
    if let Ok(mut slot) = IN_FLIGHT.lock() {
        *slot = None;
    }
}

/// Start installing `row`'s `winget` package on a dedicated thread (`started`, then
/// `crate::shell::tray::note_install_finished` to post `WM_TRAY_INSTALL_FINISHED`).
/// CONTRACT: no-op when `row.winget` is `None`, when `codecs::winget()` finds no `winget`
/// (`src/formats/codecs.rs::winget`; the Install submenu is only offered with it), when the
/// `IN_FLIGHT` lock is poisoned, or when a slot is already taken (checked and set under the same
/// lock, so at most one worker runs at a time).
pub(crate) fn install(row: &Row) {
    let Some(id) = row.winget else {
        return;
    };

    let Some(winget) = codecs::winget() else {
        return;
    };

    {
        let Ok(mut slot) = IN_FLIGHT.lock() else {
            return;
        };

        if slot.is_some() {
            return;
        }

        *slot = Some(id);
    }

    let name = row.name;

    std::thread::spawn(move || {
        started(&winget, name, id);
        crate::shell::tray::note_install_finished();
    });
}

/// Worker body: `run` the script, re-probe, then report by exit code. ORDER: `refresh_path()`
/// before `codecs::refresh()` so the winget shim just written resolves (module note).
/// `Some(0)` -> `codecs::note_installed(id)`; `Some(code)` ->
/// `dialogs::report_install_failure(name, code)` (`dialog.install_failure`); `None` (console
/// closed before `.rc`, Shell bound elapsed, or write/spawn failed) -> silent, no failure box (the
/// visible console already said why, or nothing ran).
fn started(winget: &Path, name: &'static str, id: &'static str) {
    let code = run(winget, id);

    // Before the re-probe: the shim `winget` just wrote is on a `PATH` this process was not told
    // about (module note).
    refresh_path();
    codecs::refresh();

    match code {
        Some(0) => codecs::note_installed(id),
        Some(code) => dialogs::report_install_failure(name, code),
        None => {}
    }
}

/// `(script, rc)` paths in `%TEMP%`: `rust-hover-preview-winget-{id}.cmd` and `.rc`.
/// CONTRACT: same two names as `packaging/nsis/installer.nsi::EnginesInstallStart`
/// (`$TEMP\rust-hover-preview-winget-$EnginesId.cmd` and
/// `$TEMP\rust-hover-preview-winget-$EnginesId.rc`).
fn paths(id: &str) -> (PathBuf, PathBuf) {
    let stem = format!("rust-hover-preview-winget-{id}");
    let temp = std::env::temp_dir();

    (
        temp.join(format!("{stem}.cmd")),
        temp.join(format!("{stem}.rc")),
    )
}

/// The batch script text (CRLF, ASCII-only: `cmd` reads it in its own codepage), written to the
/// `.cmd` path; `packaging/nsis/installer.nsi::EnginesInstallStart` writes the same text.
/// Contents: `winget install -e --id {id} --source winget --silent --accept-package-agreements
/// --accept-source-agreements --disable-interactivity`; on `if errorlevel 1` -> `winget source
/// update` + the same install once; then `> "{rc}" echo %ERRORLEVEL%`, message, `pause >nul`.
/// GOTCHA: `%ERRORLEVEL%` is read after the `if` block because `%VAR%` inside a parenthesized
/// block expands when the block is parsed; the redirect precedes `echo` because a digit before
/// `>` is parsed as a handle redirect (`echo 1> file` writes `ECHO is on.`, not the code).
fn script(winget: &Path, id: &str, rc: &Path) -> String {
    let install = format!(
        " install -e --id {id} --source winget --silent --accept-package-agreements \
         --accept-source-agreements --disable-interactivity"
    );

    [
        "@echo off".to_string(),
        format!("title Rust Hover Preview - installing {id}"),
        format!("\"{}\"{install}", winget.display()),
        "if errorlevel 1 (".to_string(),
        "    echo.".to_string(),
        "    echo First attempt failed. Updating the winget sources and retrying once.".to_string(),
        "    echo.".to_string(),
        format!("    \"{}\" source update", winget.display()),
        format!("    \"{}\"{install}", winget.display()),
        ")".to_string(),
        format!("> \"{}\" echo %ERRORLEVEL%", rc.display()),
        "echo.".to_string(),
        "echo Finished. This window can be closed.".to_string(),
        "pause >nul".to_string(),
    ]
    .join("\r\n")
        + "\r\n"
}

/// Write the script and start it in a new console, then wait for the `.rc` exit code: `Some(code)`
/// once it parses, `None` when `.cmd` cannot be written, spawn fails, the owned child exits
/// without writing `.rc`, or the Shell bound hits.
/// ORDER: remove stale `.rc` -> write `.cmd` -> spawn -> loop { read+parse `.rc` -> check child
/// exit -> check bound -> sleep `POLL` }.
/// Two roads: `hand_off::through_the_shell()` -> `hand_off::run(comspec, "/c \"script\"")`
/// (Shell/desktop token, no child handle; bounded by `THE_SHELLS_INSTALL_GIVES_UP_AFTER`);
/// otherwise `Command::new(comspec).args(["/c", script])` + `CREATE_NEW_CONSOLE` (owned child
/// watched via `try_wait`). No timeout on the owned child: the user closes a stuck install's
/// console and that exit ends the wait.
fn run(winget: &Path, id: &str) -> Option<i32> {
    let (path, rc) = paths(id);

    // Remove stale `.rc`: a prior run's code would otherwise be read as this install's.
    let _ = std::fs::remove_file(&rc);
    std::fs::write(&path, script(winget, id, &rc)).ok()?;

    let comspec = std::env::var_os("COMSPEC").unwrap_or_else(|| "cmd.exe".into());

    // GOTCHA: on an elevated run `hand_off::through_the_shell()` holds and the start goes through
    // `hand_off::run` (Shell/desktop token): the console is the desktop user's and `winget`
    // installs into that user's profile, not an administrator's (see `src/app/hand_off.rs`).
    // Ordinary run: spawn the console directly with `CREATE_NEW_CONSOLE`.
    let mut child = match crate::app::hand_off::through_the_shell() {
        true => {
            let line = format!("/c \"{}\"", path.display());
            let started = crate::app::hand_off::run(&comspec.to_string_lossy(), &line);

            if !started {
                return None;
            }

            Started::ThroughTheShell
        }
        false => Started::Child(
            Command::new(comspec)
                .arg("/c")
                .arg(&path)
                .creation_flags(CREATE_NEW_CONSOLE)
                .spawn()
                .ok()?,
        ),
    };

    let started_at = std::time::Instant::now();
    let shell_started = matches!(child, Started::ThroughTheShell);

    loop {
        // A `.rc` that does not parse yet may be half-written; look again next tick.
        if let Ok(text) = std::fs::read_to_string(&rc) {
            if let Ok(code) = text.trim().parse() {
                return Some(code);
            }
        }

        // Started::Child is this app's own child (`try_wait`); Started::ThroughTheShell gives no
        // process handle, so only `.rc` or the bound ends its wait.
        let console_exited = match &mut child {
            Started::Child(child) => matches!(child.try_wait(), Ok(Some(_))),
            Started::ThroughTheShell => false,
        };
        if the_wait_is_over(
            shell_started,
            console_exited,
            started_at.elapsed(),
            THE_SHELLS_INSTALL_GIVES_UP_AFTER,
        ) {
            return None;
        }

        std::thread::sleep(POLL);
    }
}

/// Whether `run`'s wait is over: `true` when the owned child `console_exited`, or when
/// `shell_started` and `elapsed >= bound`. Pure so tests can check both roads without processes.
/// WHY the Shell bound: a Shell-started console has no handle here, so a closed window would
/// otherwise hold `IN_FLIGHT` until the app exits.
fn the_wait_is_over(
    shell_started: bool,
    console_exited: bool,
    elapsed: Duration,
    bound: Duration,
) -> bool {
    if console_exited {
        return true;
    }
    shell_started && elapsed >= bound
}

/// Bound for a Shell-started install (no child handle to watch; see `run`). UNIT: 30 min;
/// long enough for the slowest installer and short enough that a console closed early releases
/// `IN_FLIGHT`. Parity: `packaging/nsis/installer.nsi::ENGINES_INSTALL_TICKS` caps its wait at
/// half an hour (7200 x 250 ms ticks) without stopping the install itself.
const THE_SHELLS_INSTALL_GIVES_UP_AFTER: Duration = Duration::from_secs(30 * 60);

/// What `run` waits on: a `Child` this app spawned, or a Shell-token start with no handle.
enum Started {
    Child(std::process::Child),
    ThroughTheShell,
}

/// Rebuild this process's `PATH` from the registry (`MACHINE_ENVIRONMENT`, `USER_ENVIRONMENT`):
/// machine `Path` then user `Path`, joined with `;`; `set_var("PATH", ...)` only when the joined
/// result is non-empty. Values are stored unexpanded (`REG_EXPAND_SZ`), so each is run through
/// `expand` with `named` (machine values then user values) as the `%name%` lookup table.
/// WHY: `winget` adds `%LOCALAPPDATA%\Microsoft\WinGet\Links` to the user `Path` and broadcasts
/// the change, but a running process keeps its old environment; re-reading lets `codecs::refresh`
/// find the new shim without a restart (module note).
fn refresh_path() {
    let machine = environment(HKEY_LOCAL_MACHINE, MACHINE_ENVIRONMENT);
    let user = environment(HKEY_CURRENT_USER, USER_ENVIRONMENT);

    let mut named: Vec<(String, String)> = machine.clone();
    named.extend(user.iter().cloned());

    let path_of = |values: &[(String, String)]| {
        values
            .iter()
            .find(|(name, _)| name.eq_ignore_ascii_case("Path"))
            .map(|(_, value)| expand(value, &named))
    };

    let composed: Vec<String> = [path_of(&machine), path_of(&user)]
        .into_iter()
        .flatten()
        .filter(|part| !part.trim().is_empty())
        .collect();

    if !composed.is_empty() {
        std::env::set_var("PATH", composed.join(";"));
    }
}

/// Enumerate one registry environment key: every value readable as text (`REG_SZ` or
/// `REG_EXPAND_SZ`, size >= 2 bytes) as `(name, unexpanded value)`; numbers, binary, and
/// `REG_MULTI_SZ` are skipped (`value_of`). Stops at the first `RegEnumValueW` error; name buffer
/// is 512 UTF-16 units; key opened `KEY_READ` (unopenable key -> empty vec).
fn environment(root: HKEY, key: &str) -> Vec<(String, String)> {
    let mut values = Vec::new();
    let key: Vec<u16> = key.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe {
        let mut handle = HKEY::default();

        if RegOpenKeyExW(root, PCWSTR(key.as_ptr()), 0, KEY_READ, &mut handle).is_err() {
            return values;
        }

        let mut index = 0;

        loop {
            let mut name = [0u16; 512];
            let mut length = name.len() as u32;

            if RegEnumValueW(
                handle,
                index,
                windows::core::PWSTR(name.as_mut_ptr()),
                &mut length,
                None,
                None,
                None,
                None,
            )
            .is_err()
            {
                break;
            }

            index += 1;

            let name = String::from_utf16_lossy(&name[..length as usize]);

            if let Some(value) = value_of(handle, &name) {
                values.push((name, value));
            }
        }

        let _ = RegCloseKey(handle);
    }

    values
}

/// Read one registry value as text regardless of size (two-call query: size then buffer), or
/// `None` when missing, `size < 2`, read fails, or type is not `REG_SZ` / `REG_EXPAND_SZ`. Leaves
/// `%name%` unexpanded (`expand` expands later against both keys); decodes via `decode`.
fn value_of(handle: HKEY, name: &str) -> Option<String> {
    let name: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe {
        let mut kind = REG_EXPAND_SZ;
        let mut size: u32 = 0;

        let sized = RegQueryValueExW(
            handle,
            PCWSTR(name.as_ptr()),
            None,
            Some(&mut kind),
            None,
            Some(&mut size),
        )
        .is_ok()
            && size >= 2;

        if !sized {
            return None;
        }

        let mut buffer = vec![0u8; size as usize];
        let read = RegQueryValueExW(
            handle,
            PCWSTR(name.as_ptr()),
            None,
            Some(&mut kind),
            Some(buffer.as_mut_ptr()),
            Some(&mut size),
        )
        .is_ok();

        if !read || (kind != REG_EXPAND_SZ && kind != windows::Win32::System::Registry::REG_SZ) {
            return None;
        }

        Some(decode(&buffer[..size.min(buffer.len() as u32) as usize]))
    }
}

/// Decode registry string bytes as UTF-16LE, stopping at the first NUL unit; odd trailing byte
/// ignored; invalid units replaced (lossy).
fn decode(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .take_while(|unit| *unit != 0)
        .collect();

    String::from_utf16_lossy(&units)
}

/// Expand `%name%` occurrences in `value` in one pass: lookup `named` (case-insensitive, first
/// match) then `std::env::var` (Windows env names are case-insensitive); substituted text is not
/// rescanned. Unknown names and an unterminated `%` are kept verbatim (an unexpanded name in a
/// `PATH` is a folder that is not there, as before).
fn expand(value: &str, named: &[(String, String)]) -> String {
    let mut expanded = String::with_capacity(value.len());
    let mut rest = value;

    while let Some(open) = rest.find('%') {
        let Some(close) = rest[open + 1..].find('%').map(|at| at + open + 1) else {
            break;
        };

        let name = &rest[open + 1..close];

        expanded.push_str(&rest[..open]);

        let found = named
            .iter()
            .find(|(other, _)| other.eq_ignore_ascii_case(name))
            .map(|(_, value)| value.clone())
            .or_else(|| std::env::var(name).ok());

        match found {
            Some(value) => expanded.push_str(&value),
            None => expanded.push_str(&rest[open..=close]),
        }

        rest = &rest[close + 1..];
    }

    expanded.push_str(rest);
    expanded
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `expand`: known `%name%` replaced case-insensitively from `named`; unknown names, plain
    /// paths, and an unterminated `%` are unchanged.
    #[test]
    fn a_path_value_is_read_with_its_names_written_out() {
        let named = vec![
            ("SystemRoot".to_string(), "S:\\Windows".to_string()),
            ("LOCALAPPDATA".to_string(), "S:\\appdata\\local".to_string()),
        ];

        assert_eq!(
            expand("%SystemRoot%\\system32;S:\\bin", &named),
            "S:\\Windows\\system32;S:\\bin"
        );
        assert_eq!(
            expand("%LOCALAPPDATA%\\Microsoft\\WinGet\\Links", &named),
            "S:\\appdata\\local\\Microsoft\\WinGet\\Links"
        );
        assert_eq!(
            expand("%NOT_A_NAME%\\bin", &named),
            "%NOT_A_NAME%\\bin",
            "a name no key holds is left as it was written"
        );
        assert_eq!(expand("S:\\bin", &named), "S:\\bin");
        assert_eq!(expand("%unterminated", &named), "%unterminated");
    }

    /// `script` contract: package id, `--source winget`, and the quoted `winget.exe install`
    /// command each appear twice (first attempt + retry); `if errorlevel 1` and `source update`
    /// present; the `.rc` path is echoed; script is ASCII-only (`cmd` codepage).
    #[test]
    fn the_script_carries_the_package_both_installs_and_where_the_code_is_left() {
        let winget = Path::new("S:\\winget\\winget.exe");
        let rc = Path::new("S:\\temp\\rust-hover-preview-winget-Gyan.FFmpeg.rc");

        let script = script(winget, "Gyan.FFmpeg", rc);
        let written = script.to_ascii_lowercase();

        assert_eq!(written.matches("--id gyan.ffmpeg").count(), 2);
        assert_eq!(written.matches("--source winget").count(), 2);
        assert_eq!(
            written
                .matches("\"s:\\winget\\winget.exe\" install")
                .count(),
            2
        );
        assert!(
            written.contains("if errorlevel 1"),
            "the retry is the script's"
        );
        assert!(
            written.contains("source update"),
            "and so is the source update"
        );
        assert!(written.contains("s:\\temp\\rust-hover-preview-winget-gyan.ffmpeg.rc"));
        assert!(
            script.is_ascii(),
            "cmd reads a batch file in its own codepage"
        );
    }

    /// `the_wait_is_over`: an owned child exit ends the wait regardless of elapsed time; a
    /// Shell-started install has no child exit signal and ends only at the bound; bound <= 1 h.
    #[test]
    fn the_wait_ends_on_a_console_exit_or_the_shells_bound() {
        let bound = THE_SHELLS_INSTALL_GIVES_UP_AFTER;

        assert!(
            !the_wait_is_over(false, false, bound * 10, bound),
            "a console this side holds is watched for as long as it runs, not timed"
        );
        assert!(
            the_wait_is_over(false, true, Duration::ZERO, bound),
            "a console that left without writing the code ends the wait"
        );
        assert!(
            !the_wait_is_over(true, false, bound - Duration::from_millis(1), bound),
            "the Shell's install is still waited on before its bound"
        );
        assert!(
            the_wait_is_over(true, false, bound, bound),
            "and given up at the bound rather than for hours"
        );
        assert!(bound <= Duration::from_secs(60 * 60));
    }
}
