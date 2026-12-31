//! This app's message boxes: yes/no questions with app-named buttons, and report boxes.
//!
//! `MessageBoxW` is the platform dialog. Boxes are ownerless (`HWND::default()`) and pass
//! `MB_SETFOREGROUND`; the tray window is a hidden `WS_POPUP`, and a message box owns no window of
//! this app's, so it is modal to nothing. `Yes`/`No` are the platform's labels; callers' labels are
//! applied to `IDYES`/`IDNO` by `hook` on `HCBT_ACTIVATE`.
//!
//! The one question about a window of this app's own — the `Custom Preview` editor's delete — is not
//! asked here: it is the app-themed card `src/ui/ask_card.rs::ask` (same palette, no platform sound).
//!
//! GOTCHA: a message box is modal to nothing, so the tray suppresses its context menu while any
//! dialog is up via `is_confirming()` (`src/shell/tray/event_loop.rs`). `begin`/`end` pair the
//! gated dialogs: `confirm`/`report` here, `src/app/updates.rs::ask`, and `src/ui/ask_card.rs::ask`.
//! `src/app/updates.rs::download_failed` calls `MessageBoxW` directly without the gate.

use std::cell::RefCell;
use std::ffi::c_void;
use std::sync::atomic::{AtomicBool, Ordering};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    CallNextHookEx, GetDlgItem, MessageBoxW, SetWindowTextW, SetWindowsHookExW,
    UnhookWindowsHookEx, HCBT_ACTIVATE, IDNO, IDYES, MB_DEFBUTTON2, MB_ICONINFORMATION,
    MB_ICONWARNING, MB_OK, MB_SETFOREGROUND, MB_YESNO, MESSAGEBOX_STYLE, WH_CBT,
};

/// Title caption for message boxes asked by `confirm` and `report`.
/// GOTCHA: `src/app/updates.rs::{ask,download_failed}` hardcode the same literal; `ask_card` cards
/// carry their own heading.
const CAPTION: &str = "Rust Hover Preview";

/// Maximum settings named line-by-line in the reset question before the rest are collapsed.
/// UNIT: count of `changes` rows (sorted by key by the producer); the remainder becomes one
/// `dialog.reset_settings.more` line with `changes.len() - NAMED_SETTINGS`. WHY: long key lists
/// are unreadable.
const NAMED_SETTINGS: usize = 8;

/// True between `begin` and `end` while an app dialog (message box or custom card) is up.
static CONFIRMING: AtomicBool = AtomicBool::new(false);

thread_local! {
    /// `(affirmative, negative)` labels `hook` applies to `IDYES`/`IDNO`; thread-local, persists
    /// until overwritten.
    static BUTTON_NAMES: RefCell<Option<(String, String)>> = const { RefCell::new(None) };
}

/// Whether any app dialog is currently up (read by the tray menu gate).
pub(crate) fn is_confirming() -> bool {
    CONFIRMING.load(Ordering::SeqCst)
}

/// Mark a dialog as up; pair with `end` around the blocking dialog call.
///
/// INVARIANT: `CONFIRMING` is a single `AtomicBool`, not a refcount — a nested or concurrent
/// dialog's `end` clears the flag while the other dialog is still up, so dialogs are expected one at
/// a time. Callers must reach `end` on every path after `begin`.
pub(crate) fn begin() {
    CONFIRMING.store(true, Ordering::SeqCst);
}

/// Clear the dialog-up flag set by `begin`.
pub(crate) fn end() {
    CONFIRMING.store(false, Ordering::SeqCst);
}

/// Store `(affirmative, negative)` labels for the next `hook`-renamed message box on this thread.
///
/// CONTRACT: thread-local and never cleared — `hook` reads the latest value on every
/// `HCBT_ACTIVATE`, so set it before installing the hook. `hook` renames only `IDYES` and `IDNO`;
/// other buttons (e.g. `IDCANCEL` in `src/app/updates.rs::ask`) keep platform labels.
pub(crate) fn set_button_names(affirmative: &str, negative: &str) {
    BUTTON_NAMES.with(|names| {
        *names.borrow_mut() = Some((affirmative.to_string(), negative.to_string()));
    });
}

/// `WH_CBT` hook callback that renames the activated dialog's `IDYES`/`IDNO` buttons from the
/// thread-local `BUTTON_NAMES`; always chains `CallNextHookEx`.
///
/// Installed with `SetWindowsHookExW(..., None, GetCurrentThreadId())`, so it only sees windows of
/// the asking thread and its life is one dialog (the caller unhooks after `MessageBoxW` returns).
/// `HCBT_ACTIVATE` is the first moment the dialog's buttons exist; `GetDlgItem` returning `Err`
/// (any window without children at those ids) leaves the window untouched.
///
/// SAFETY: signature and return follow `HOOKPROC`; `wparam` is the activating `HWND` on
/// `HCBT_ACTIVATE`.
pub(crate) unsafe extern "system" fn hook(code: i32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    if code == HCBT_ACTIVATE as i32 {
        let dialog = HWND(wparam.0 as *mut c_void);

        BUTTON_NAMES.with(|names| {
            if let Some((affirmative, negative)) = names.borrow().as_ref() {
                for (id, label) in [(IDYES, affirmative), (IDNO, negative)] {
                    if let Ok(button) = GetDlgItem(dialog, id.0) {
                        let text = wide(label);
                        let _ = SetWindowTextW(button, PCWSTR(text.as_ptr()));
                    }
                }
            }
        });
    }

    CallNextHookEx(None, code, wparam, lparam)
}

/// Ask a yes/no question with `affirmative` on `IDYES` and `dialog.cancel` on `IDNO`.
///
/// CONTRACT: returns `true` only when `MessageBoxW` returns `IDYES`; any other result (including a
/// failed box, `0`) returns `false`. `MB_DEFBUTTON2` makes the negative button the default, so
/// Enter or a stray Space takes the answer that changes nothing. `icon` is caller-chosen
/// (`MB_ICONWARNING` for resets/elevation, `MB_ICONINFORMATION` for page/install questions).
///
/// The box is ownerless (`HWND::default()`) and `MB_SETFOREGROUND`: the tray window is a hidden
/// `WS_POPUP`, so the box is made foreground rather than owned. GOTCHA: if `SetWindowsHookExW`
/// fails, the box still runs with platform `Yes`/`No` labels and the same `IDYES` return mapping.
/// The one question about a window of this app's own is `src/ui/ask_card.rs::ask`, not here.
fn confirm(text: &str, affirmative: &str, icon: MESSAGEBOX_STYLE) -> bool {
    let caption = wide(CAPTION);
    let text = wide(text);

    set_button_names(affirmative, &crate::lang::tr!("dialog.cancel"));
    begin();

    let hook = unsafe { SetWindowsHookExW(WH_CBT, Some(hook), None, GetCurrentThreadId()) };

    let answer = unsafe {
        MessageBoxW(
            HWND::default(),
            PCWSTR(text.as_ptr()),
            PCWSTR(caption.as_ptr()),
            MB_YESNO | icon | MB_DEFBUTTON2 | MB_SETFOREGROUND,
        )
    };

    if let Ok(hook) = hook {
        unsafe {
            let _ = UnhookWindowsHookEx(hook);
        }
    }

    end();

    answer == IDYES
}

/// Ask to reset settings to recommended values, naming at most `NAMED_SETTINGS` changes.
///
/// `changes` is `AppConfig::settings_apart_from_recommended` rows `(key, now, recommended)` sorted
/// by key: `config.ini` key names and values, never translated. Each of the first `NAMED_SETTINGS`
/// gets a `dialog.reset_settings.change` line; the rest become one `dialog.reset_settings.more`
/// count. Intro/outro state extension lists are untouched (`reset_to_recommended` keeps them).
pub(crate) fn confirm_reset_settings(changes: &[(String, String, String)]) -> bool {
    // `key`/`now`/`recommended` are config.ini spellings, passed untranslated; templates are
    // `change` per line, `more` for the remainder, plus `intro`/`outro`.
    let mut text = crate::lang::tr!("dialog.reset_settings.intro");

    for (key, now, recommended) in changes.iter().take(NAMED_SETTINGS) {
        text.push_str(&crate::lang::trf!(
            "dialog.reset_settings.change",
            key => key, now => now, recommended => recommended
        ));
        text.push('\n');
    }

    if changes.len() > NAMED_SETTINGS {
        text.push_str(&crate::lang::trf!(
            "dialog.reset_settings.more",
            count => (changes.len() - NAMED_SETTINGS).to_string()
        ));
        text.push('\n');
    }

    text.push_str(&crate::lang::tr!("dialog.reset_settings.outro"));

    confirm(&text, &crate::lang::tr!("dialog.reset"), MB_ICONWARNING)
}

/// Ask to replace extension lists with built-in ones, naming `sections` joined by ", ".
///
/// `sections` is `AppConfig::lists_apart_from_built_in` (sorted non-`[settings]` section names).
/// GOTCHA: that list also carries `[custom:*]` preset sections although `reset_extension_lists`
/// only restores `LIST` rows (`src/config/config/settings_io.rs::lists_apart_from_built_in`).
pub(crate) fn confirm_reset_lists(sections: &[String]) -> bool {
    let text = crate::lang::trf!("dialog.reset_lists", sections => sections.join(", "));

    confirm(&text, &crate::lang::tr!("dialog.reset"), MB_ICONWARNING)
}

/// Ask whether to open the download page of a missing `Components` row (`name`, `url` from
/// `src/formats/codecs.rs::Row`; yes calls `src/shell/tray/commands/setters.rs::open_link`).
///
/// `dialog.open_page` prints both name and URL, so what a yes opens is visible first; nothing is
/// installed or fetched here and No changes nothing, hence the information icon (not a warning).
pub(crate) fn confirm_open_page(name: &str, url: &str) -> bool {
    let text = crate::lang::trf!("dialog.open_page", name => name, url => url);

    confirm(&text, &crate::lang::tr!("dialog.open"), MB_ICONINFORMATION)
}

/// Ask whether to install a `Components → Install` row with `winget` (`name`, package `id` from
/// `src/formats/codecs.rs::installable` / `Row::winget`).
///
/// `dialog.install` prints both name and package id before anything runs (a download, installer,
/// and possibly the package's own UAC prompt). Yes calls `src/app/winget.rs::install`, which opens
/// a console window showing progress; a failure is reported by `report_install_failure`.
pub(crate) fn confirm_install(name: &str, id: &str) -> bool {
    let text = crate::lang::trf!("dialog.install", name => name, id => id);

    confirm(
        &text,
        &crate::lang::tr!("dialog.install_button"),
        MB_ICONINFORMATION,
    )
}

/// Ask before turning `Elevate Hand-Offs (Warning)` on (`dialog.elevate_hand_offs`, warning icon).
///
/// Shown only in the off -> on direction
/// (`src/shell/tray/commands/toggles.rs::toggle_elevate_hand_offs`); turning off asks nothing. The
/// text names the hand-offs that then inherit this process's administrator token while elevated
/// (default app, Open With, Open Path, Edit Config.ini, release and engine pages, winget, update
/// installer), states that preview engines are unaffected (started directly by this app; see
/// `src/app/hand_off.rs`), and that nothing is restarted: the setting is read at the next hand-off,
/// and running programs keep their token.
pub(crate) fn confirm_elevate_hand_offs() -> bool {
    confirm(
        &crate::lang::tr!("dialog.elevate_hand_offs"),
        &crate::lang::tr!("dialog.turn_on"),
        MB_ICONWARNING,
    )
}

/// Report a failed `winget` install (`dialog.install_failure`): engine name, exit code, the
/// still-open console window showing why, and that nothing else changed.
/// Called from `src/app/winget.rs::started` for a nonzero code.
pub(crate) fn report_install_failure(name: &str, code: i32) {
    report(&crate::lang::trf!(
        "dialog.install_failure",
        name => name, code => code.to_string()
    ));
}

/// Report a picked FFmpeg file whose folder lacks `ffmpeg.exe`, `ffplay.exe` or `ffprobe.exe`
/// (`dialog.ffmpeg_folder_incomplete`). Any of the three is a valid pick; the folder must hold all
/// three (`src/formats/codecs.rs::ffmpeg_installation_of`).
pub(crate) fn report_ffmpeg_folder_incomplete() {
    report(&crate::lang::tr!("dialog.ffmpeg_folder_incomplete"));
}

/// Report a non-settled `startup::Outcome` (`dialog.startup_failure.text` wrapping a state line).
///
/// CONTRACT: `MarkRefused { on }` delegates to `report_mark_failure`, `TaskStayed` to
/// `report_task_stayed`; `NotWritten { held }` picks `not_written_on` when `held` (old entry still
/// starts the app) or `not_written_off` when not; `NeedsElevation` -> `needs_elevation`,
/// `TaskRefused` -> `task_refused`, anything else (`AnotherAccount`, `Settled`) -> `other`. Callers
/// gate on `!outcome.settled()`.
pub(crate) fn report_startup_failure(outcome: crate::app::startup::Outcome) {
    // WHY: the exe compatibility mark is not a startup entry; a "startup entry could not be
    // written" box would name the wrong thing — the machine refused the flag Windows reads for
    // launches that are not a logon's.
    if let crate::app::startup::Outcome::MarkRefused { on } = outcome {
        report_mark_failure(on);
        return;
    }

    // TaskStayed is a half-applied row, not a failed write: the Run value is written and a logon
    // also starts the elevated task that was meant to go away.
    if let crate::app::startup::Outcome::TaskStayed = outcome {
        report_task_stayed();
        return;
    }

    let state = match outcome {
        // `held`: what the machine still holds — false: no working entry (nothing starts at logon);
        // true: an old entry (Run value or task) may still start the app.
        crate::app::startup::Outcome::NotWritten { held: false } => {
            crate::lang::tr!("dialog.startup_failure.not_written_off")
        }
        crate::app::startup::Outcome::NotWritten { held: true } => {
            crate::lang::tr!("dialog.startup_failure.not_written_on")
        }
        crate::app::startup::Outcome::NeedsElevation => {
            crate::lang::tr!("dialog.startup_failure.needs_elevation")
        }
        crate::app::startup::Outcome::TaskRefused => {
            crate::lang::tr!("dialog.startup_failure.task_refused")
        }
        _ => crate::lang::tr!("dialog.startup_failure.other"),
    };

    let text = crate::lang::trf!("dialog.startup_failure.text", state => state);

    report(&text);
}

/// Report `Outcome::MarkRefused { on }` — the exe's *Run this program as an administrator*
/// compatibility mark did not follow the `Run as Administrator` row.
///
/// `on`: mark not accepted; the task still starts the app elevated at logon, but a manual launch
/// stays unelevated (`dialog.mark_failure.on`). `off`: mark not removed; the ordinary `Run` entry
/// is in place beside it, and Windows starts no `Run` value whose file asks for elevation, so
/// nothing starts at logon (`dialog.mark_failure.off`).
fn report_mark_failure(on: bool) {
    let text = match on {
        true => crate::lang::tr!("dialog.mark_failure.on"),
        false => crate::lang::tr!("dialog.mark_failure.off"),
    };

    report(&text);
}

/// Report `Outcome::TaskStayed`: the ordinary `Run` value is in place but the elevated scheduled
/// task could not be removed.
///
/// A logon now starts the app twice — unelevated from the value and elevated from the task
/// (`dialog.task_stayed` tells the user to toggle the row off/on or delete the task). Reached via
/// `report_startup_failure`.
fn report_task_stayed() {
    report(&crate::lang::tr!("dialog.task_stayed"));
}

/// Report that the setting write succeeded but this tray could not be replaced by the new copy
/// (`dialog.restart_failure`).
///
/// The machine holds what the row asked for (task+mark for an elevated start, the ordinary entry
/// without them otherwise); the running process is still the old one. Text tells the user to exit
/// from the tray and start the app again; this process stays up so the app is not gone.
pub(crate) fn report_restart_failure() {
    report(&crate::lang::tr!("dialog.restart_failure"));
}

/// Report `src/lang/mod.rs::open_folder` failure (`dialog.language.open_folder_failed`): folder
/// lookup/creation, template seeding, or opening in Explorer failed; includes the reason string.
pub(crate) fn report_language_folder_failure(reason: &str) {
    report(&crate::lang::trf!(
        "dialog.language.open_folder_failed",
        reason => reason
    ));
}

/// Report `src/lang/mod.rs::merge_missing` failure (`dialog.language.merge_failed`) with the
/// reason. CONTRACT: a read/decode/parse failure refuses the merge and writes nothing (the file is
/// never overwritten with a partial map).
pub(crate) fn report_language_merge_failed(reason: &str) {
    report(&crate::lang::trf!(
        "dialog.language.merge_failed",
        reason => reason
    ));
}

/// Report `src/lang/mod.rs::use_built_in` failure (`dialog.language.use_builtin_failed`): the
/// `<locale>.json` could not be renamed to `<locale>.json.bak` or the locale was unknown.
pub(crate) fn report_language_use_builtin_failed(reason: &str) {
    report(&crate::lang::trf!(
        "dialog.language.use_builtin_failed",
        reason => reason
    ));
}

/// Show a report box (`MB_OK`, warning icon, `MB_SETFOREGROUND`) for an outcome that cannot be
/// refused; blocks until dismissed.
///
/// Shares `begin`/`end`, so the tray menu gate covers it too. Runs on the reporting thread — for a
/// failed `winget` install that is the worker (`src/app/winget.rs::started`).
fn report(text: &str) {
    let caption = wide(CAPTION);
    let text = wide(text);

    begin();

    unsafe {
        MessageBoxW(
            HWND::default(),
            PCWSTR(text.as_ptr()),
            PCWSTR(caption.as_ptr()),
            MB_OK | MB_ICONWARNING | MB_SETFOREGROUND,
        );
    }

    end();
}

/// Encode `text` as NUL-terminated UTF-16 code units (`Vec<u16>`) for Win32 wide-string APIs.
fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}
