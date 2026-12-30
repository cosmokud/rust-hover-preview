//! Machine facts about accounts and elevation: process/desktop user SIDs, desktop account name,
//! Shell process id, and whether this process token is elevated.
//!
//! Consumers: `src/app/startup.rs` redirects the startup `Run` key into the desktop account's
//! `HKEY_USERS` hive when this process runs as another account and names the desktop account in the
//! scheduled-task XML; `src/app/hand_off.rs` duplicates the Shell's token for de-elevated starts;
//! `src/engines/webview_host.rs::create_environment` adds WebView2 `--no-sandbox` when elevated;
//! `src/ui/preview_window/pin_drop.rs` opts `WM_DROPFILES` back in on elevated pins;
//! `src/shell/tray/menus.rs` enables `Elevate Hand-Offs` from it.
//!
//! WHY the two SIDs are compared: an administrator who answers UAC with their own credentials
//! elevates inside their own account (one SID, one `HKEY_CURRENT_USER`, the `Run` entry the next
//! logon reads). A standard user whose elevation prompt is answered by another administrator's
//! credentials runs as that administrator: `HKEY_CURRENT_USER` is then the administrator's hive,
//! an entry written there belongs to an account that will never log on, and the desktop's own logon
//! starts nothing. The desktop's account is read from the Shell's own token (`explorer.exe`, via
//! `GetShellWindow`), not guessed, because `explorer.exe` is the one process in the session that is
//! certainly the desk the user is sitting at.
//!
//! Token access fails asymmetrically: a higher-integrity process can open a lower one's token, a
//! medium-integrity process cannot read a higher one's. Any failure answers `None`, which callers
//! treat as the ordinary case (same account, no redirect). GOTCHA: results are cached in `OnceLock`s
//! for process life, so the first failure stays `None`/`false`.

use std::mem::size_of;
use std::sync::OnceLock;

use windows::core::{PCWSTR, PWSTR};
use windows::Win32::Foundation::{CloseHandle, LocalFree, HANDLE, HLOCAL};
use windows::Win32::Security::Authorization::ConvertSidToStringSidW;
use windows::Win32::Security::{
    GetTokenInformation, LookupAccountSidW, TokenElevation, TokenUser, PSID, SID_NAME_USE,
    TOKEN_ELEVATION, TOKEN_QUERY, TOKEN_USER,
};
use windows::Win32::System::Threading::{
    GetCurrentProcess, OpenProcess, OpenProcessToken, PROCESS_QUERY_LIMITED_INFORMATION,
};
use windows::Win32::UI::WindowsAndMessaging::{GetShellWindow, GetWindowThreadProcessId};

/// Whether this process's token is elevated (`TokenElevation.TokenIsElevated != 0`), read once
/// and cached for process life.
///
/// GOTCHA: any token-open/query failure answers `false` and stays cached; elevation cannot change
/// while the process lives. Consumers: `src/app/hand_off.rs::through_the_shell`, WebView2 `--no-sandbox`
/// (`src/engines/webview_host.rs::create_environment`), elevated-pin `WM_DROPFILES`
/// (`src/ui/preview_window/pin_drop.rs`), tray row enablement (`src/shell/tray/menus.rs`).
pub(crate) fn is_elevated() -> bool {
    static ELEVATED: OnceLock<bool> = OnceLock::new();

    *ELEVATED.get_or_init(|| token_is_elevated(unsafe { GetCurrentProcess() }).unwrap_or(false))
}

/// SID string of the desktop account — the Shell process's `TokenUser` — cached; `None` if there
/// is no Shell window or the Shell process/token/SID cannot be read.
///
/// GOTCHA: `None` is cached for process life; a medium/unelevated reader may not open a
/// higher-integrity Shell token.
pub(crate) fn desktop_user_sid() -> Option<String> {
    static SID: OnceLock<Option<String>> = OnceLock::new();

    SID.get_or_init(|| {
        let pid = shell_process_id()?;

        // PROCESS_QUERY_LIMITED_INFORMATION is the least access that allows OpenProcessToken; the
        // process handle is ours and closed here (`user_sid_of` opens and closes the token).
        let process = unsafe { OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) }.ok()?;
        let sid = user_sid_of(process);
        unsafe {
            let _ = CloseHandle(process);
        }
        sid
    })
    .clone()
}

/// PID of the Shell process behind `GetShellWindow` (`GetWindowThreadProcessId`), or `None` when
/// there is no Shell window / the pid is 0.
///
/// The Shell's token names the desktop account and is the token `app::hand_off` duplicates for
/// every de-elevated start (`CreateProcessWithTokenW`).
pub(crate) fn shell_process_id() -> Option<u32> {
    // SAFETY: `GetShellWindow` returns a window handle or null; `GetWindowThreadProcessId` only
    // writes the local pid.
    let pid = unsafe {
        let shell = GetShellWindow();
        if shell.is_invalid() {
            return None;
        }
        let mut pid = 0u32;
        GetWindowThreadProcessId(shell, Some(&mut pid));
        pid
    };

    (pid != 0).then_some(pid)
}

/// SID string of this process's own token (`TokenUser`), cached; `None` if the token cannot be
/// opened or queried.
pub(crate) fn our_user_sid() -> Option<String> {
    static SID: OnceLock<Option<String>> = OnceLock::new();

    SID.get_or_init(|| user_sid_of(unsafe { GetCurrentProcess() }))
        .clone()
}

/// Account name for the scheduled task's logon trigger and principal (`DOMAIN\user`, normally
/// `MACHINE\user`); cached in a `OnceLock`.
///
/// `desktop_user_sid` -> `account_name_of`; if the SID exists but `LookupAccountSidW` fails, falls
/// back to the bare `USERNAME` environment variable (no domain prefix); no Shell SID -> `None`
/// with no fallback. GOTCHA: the fallback is this process's `USERNAME`, not the Shell's account.
/// XREF: `src/app/startup.rs::enable_the_task`.
pub(crate) fn desktop_user_name() -> Option<String> {
    static NAME: OnceLock<Option<String>> = OnceLock::new();

    NAME.get_or_init(|| {
        let sid = desktop_user_sid()?;
        account_name_of(&sid).or_else(|| std::env::var("USERNAME").ok())
    })
    .clone()
}

/// Resolve a SID string with `LookupAccountSidW` to `DOMAIN\user` (just `user` when the domain
/// is empty); `None` on parse or lookup failure.
///
/// GOTCHA: fixed 256-unit UTF-16 buffers with no retry on `ERROR_INSUFFICIENT_BUFFER`.
fn account_name_of(sid: &str) -> Option<String> {
    let sid = sid_bytes_of(sid)?;

    let mut name = [0u16; 256];
    let mut name_len = name.len() as u32;
    let mut domain = [0u16; 256];
    let mut domain_len = domain.len() as u32;
    let mut kind = SID_NAME_USE::default();

    // SAFETY: `sid` is a local buffer this function owns and `sid_bytes_of` built with the
    // sub-authority count at byte 1; name/domain/kind/lengths are locals sized beside the call.
    unsafe {
        LookupAccountSidW(
            PCWSTR::null(),
            PSID(sid.as_ptr().cast_mut().cast()),
            PWSTR(name.as_mut_ptr()),
            &mut name_len,
            PWSTR(domain.as_mut_ptr()),
            &mut domain_len,
            &mut kind,
        )
    }
    .ok()?;

    let name = String::from_utf16_lossy(&name[..name_len as usize]);
    let domain = String::from_utf16_lossy(&domain[..domain_len as usize]);

    Some(match domain.is_empty() {
        true => name,
        false => format!("{domain}\\{name}"),
    })
}

/// Parse a string SID (`S-1-5-21-...`) into the binary `SID` layout `LookupAccountSidW` expects.
///
/// Format: `S-<revision>-<authority>-<sub-authority>...`; the authority is a decimal `u64` (low
/// 48 bits kept, big-endian) or one of the named forms `SEC`=1, `NW`=5, `MD`=15 — any other name
/// fails. Returns `None` on any parse failure, never an all-zero SID (which would name the wrong
/// account).
/// UNIT: byte 0 revision, byte 1 sub-authority count, bytes 2..8 big-endian authority, then each
/// sub-authority as little-endian `u32`; total `8 + 4 * count` bytes.
/// GOTCHA: no bounds check for >255 sub-authorities or a >48-bit numeric authority (count and
/// authority truncate); inputs come from Shell `ConvertSidToStringSidW` strings.
fn sid_bytes_of(text: &str) -> Option<Vec<u8>> {
    let mut parts = text.trim().split('-');

    if !parts.next()?.eq_ignore_ascii_case("S") {
        return None;
    }

    let revision: u8 = parts.next()?.parse().ok()?;
    let authority = parts.next()?;
    let authority: [u8; 6] = match authority.parse::<u64>() {
        // SID authority is 48-bit big-endian: keep the low 6 bytes of the parsed u64.
        Ok(value) => {
            let bytes = value.to_be_bytes();
            bytes[2..].try_into().ok()?
        }
        Err(_) => {
            // Named authorities accepted: SEC=1, NW=5, MD=15; any other name returns None.
            let mut bytes = [0u8; 6];
            match authority.to_ascii_uppercase().as_str() {
                "SEC" => bytes[5] = 1,
                "NW" => bytes[5] = 5,
                "MD" => bytes[5] = 15,
                _ => return None,
            }
            bytes
        }
    };

    let sub_authorities: Vec<u32> = parts
        .map(|part| part.parse::<u32>().ok())
        .collect::<Option<Vec<u32>>>()?;

    // Binary SID layout: revision u8, sub-authority count u8, 6-byte big-endian authority, then
    // little-endian u32 sub-authorities (header 8 bytes).
    let mut bytes = Vec::with_capacity(8 + sub_authorities.len() * 4);
    bytes.push(revision);
    bytes.push(sub_authorities.len() as u8);
    bytes.extend_from_slice(&authority);
    for authority in sub_authorities {
        bytes.extend_from_slice(&authority.to_le_bytes());
    }

    Some(bytes)
}

/// True when the desktop account SID and this process's SID differ (ASCII case-insensitive).
///
/// CONTRACT: either SID missing -> `false` (ordinary run). A missing answer must not redirect the
/// startup write away from `HKEY_CURRENT_USER`; `src/app/startup.rs::redirected_hive` uses this to
/// decide whether to write under the desktop account's `HKEY_USERS` hive.
pub(crate) fn runs_under_another_account() -> bool {
    !same_account(&desktop_user_sid(), &our_user_sid())
}

/// True unless both SIDs are present and differ (ASCII case-insensitive); a missing SID on either
/// side counts as same.
fn same_account(left: &Option<String>, right: &Option<String>) -> bool {
    match (left, right) {
        (Some(left), Some(right)) => left.eq_ignore_ascii_case(right),
        _ => true,
    }
}

/// `TokenUser` SID string for `process`'s token; opens and closes the token (`TOKEN_QUERY`);
/// `None` on any failure.
fn user_sid_of(process: HANDLE) -> Option<String> {
    let token = open_token(process)?;
    let sid = token_user_sid(token);
    // SAFETY: the handle `open_token` made and nothing else holds.
    unsafe {
        let _ = CloseHandle(token);
    }
    sid
}

/// Open `process`'s token with `TOKEN_QUERY`; caller must `CloseHandle` the returned handle.
fn open_token(process: HANDLE) -> Option<HANDLE> {
    let mut token = HANDLE::default();
    // SAFETY: writes the handle into a caller-owned local; the caller closes it.
    unsafe { OpenProcessToken(process, TOKEN_QUERY, &mut token) }.ok()?;
    Some(token)
}

/// `TokenUser` SID string for `token`; `None` on failure.
///
/// `GetTokenInformation` is asked twice: no buffer for the needed size (expected failure), then
/// the sized buffer. GOTCHA: `TOKEN_USER::User.Sid` points into the local `buffer`; it is only
/// used by `sid_as_text` before `buffer` drops, and the struct is read unaligned from `Vec<u8>`.
fn token_user_sid(token: HANDLE) -> Option<String> {
    let mut needed = 0u32;
    // SAFETY: no buffer is offered; the expected failure reports the required size in `needed`.
    let _ = unsafe { GetTokenInformation(token, TokenUser, None, 0, &mut needed as *mut u32) };

    if needed == 0 {
        return None;
    }

    let mut buffer = vec![0u8; needed as usize];
    // SAFETY: the buffer is `needed` bytes, the size the first call reported.
    unsafe {
        GetTokenInformation(
            token,
            TokenUser,
            Some(buffer.as_mut_ptr().cast()),
            needed,
            &mut needed as *mut u32,
        )
    }
    .ok()?;

    // SAFETY: reads a `TOKEN_USER` unaligned from `buffer`; its `User.Sid` points into `buffer`,
    // which outlives the `sid_as_text` call below.
    let user: TOKEN_USER = unsafe { std::ptr::read_unaligned(buffer.as_ptr().cast()) };

    sid_as_text(user.User.Sid)
}

/// Convert a valid `PSID` to the `S-1-...` string `ConvertSidToStringSidW` produces; `None` on
/// failure. Frees the API-allocated string in all success paths.
fn sid_as_text(sid: PSID) -> Option<String> {
    if sid.is_invalid() {
        return None;
    }

    let mut text = PWSTR::null();
    // SAFETY: writes a `PWSTR` local; the string is allocated by the API and freed below.
    unsafe { ConvertSidToStringSidW(sid, &mut text) }.ok()?;

    // SAFETY: reads the API-allocated NUL-terminated string once.
    let spelled = unsafe { text.to_string().ok() };

    // SAFETY: frees the `LocalAlloc`'d string whether or not reading it succeeded.
    unsafe {
        let _ = LocalFree(HLOCAL(text.0.cast()));
    }

    spelled
}

/// Read `TokenElevation` from `process`'s token; opens and closes the token; `None` on failure.
fn token_is_elevated(process: HANDLE) -> Option<bool> {
    let token = open_token(process)?;

    let mut elevation = TOKEN_ELEVATION::default();
    let mut needed = 0u32;
    // SAFETY: offers a local `TOKEN_ELEVATION` with its size; the token is closed after the read.
    let asked = unsafe {
        GetTokenInformation(
            token,
            TokenElevation,
            Some((&mut elevation as *mut TOKEN_ELEVATION).cast()),
            size_of::<TOKEN_ELEVATION>() as u32,
            &mut needed as *mut u32,
        )
    };
    // SAFETY: the handle `open_token` made and nothing else holds.
    unsafe {
        let _ = CloseHandle(token);
    }

    asked.ok()?;
    Some(elevation.TokenIsElevated != 0)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_answer_that_cannot_be_had_is_not_another_account() {
        // A missing SID on either side reads as the ordinary run, not a redirect: the running
        // account's own startup entry is the safe wrong answer, another account's hive is not.
        // Equal SID strings match ASCII case-insensitively.
        assert!(same_account(
            &Some("S-1-5-21-1".into()),
            &Some("S-1-5-21-1".into())
        ));
        assert!(same_account(
            &Some("S-1-5-21-1".into()),
            &Some("s-1-5-21-1".into())
        ));
        // And an answer that is missing on either side is not a difference to act on.
        assert!(same_account(&None, &Some("S-1-5-21-1".into())));
        assert!(same_account(&Some("S-1-5-21-1".into()), &None));
        assert!(!same_account(
            &Some("S-1-5-21-1".into()),
            &Some("S-1-5-21-2".into())
        ));
    }

    #[test]
    fn elevation_is_answered_once_and_kept() {
        // The token cannot change while the process lives, so both readings are one cached answer;
        // a machine where this process cannot open its token answers `false` instead of failing
        // the test.
        assert_eq!(is_elevated(), is_elevated());
    }

    #[test]
    fn a_sid_spelling_is_parsed_back_into_the_bytes_of_one() {
        // `S-1-5-21-...-1001` is revision 1, authority 5, and five sub-authorities (`21`, three
        // 32-bit domain identifiers, account RID `1001`) — the shape a local account's SID string
        // has from `ConvertSidToStringSidW`.
        let bytes = sid_bytes_of("S-1-5-21-3623811015-3361044348-30300820-1001")
            .expect("a SID the Shell spelled is one this reads");

        assert_eq!(bytes[0], 1, "the revision");
        assert_eq!(
            bytes[1], 5,
            "five sub-authorities: the four groups and the account's id"
        );
        assert_eq!(bytes[2..8], [0, 0, 0, 0, 0, 5], "the authority, big-endian");
        assert_eq!(
            u32::from_le_bytes(bytes[12..16].try_into().unwrap()),
            3623811015,
            "the first of the four groups that name a local account"
        );
        assert_eq!(
            u32::from_le_bytes(bytes[24..28].try_into().unwrap()),
            1001,
            "the account's own id is the last sub-authority"
        );

        // Named authorities map to their numeric values (SEC=1, NW=5).
        assert_eq!(
            sid_bytes_of("S-1-SEC-0")
                .expect("`SEC` is one of the names")
                .get(2..8),
            Some(&[0, 0, 0, 0, 0, 1][..])
        );
        assert_eq!(
            sid_bytes_of("S-1-NW-32").expect("so is `NW`").get(2..8),
            Some(&[0, 0, 0, 0, 0, 5][..])
        );

        // Non-SID strings return None rather than an all-zero SID.
        for text in ["", "S-1", "S-x-5-1", "not a sid", "S-1-QQ-1", "S-1-5-x"] {
            assert_eq!(sid_bytes_of(text), None, "`{text}` is not a SID");
        }
    }
}
