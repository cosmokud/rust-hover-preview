//! Update checks and install: asks GitHub release assets for a version newer than this build,
//! then fetches and runs its installer only on user request or silent auto-update.
//!
//! CONTRACT: update source is `version.txt` at `releases/latest/download` (4 KiB cap), parsed
//! as `[v]MAJOR.MINOR.PATCH` (`parse_version`) and compared by `is_newer` against
//! `CARGO_PKG_VERSION`; the installer is the release asset
//! `rust-hover-preview_{version}_x64-setup.exe` under tag `v{version}` (`installer_path`).
//! Three asking moments share one period: run start (`src/main.rs`), every tray-menu open
//! (`src/shell/tray/menus.rs::try_show_context_menu`), and the tray hours timer
//! (`src/shell/tray/ids.rs::TIMER_CHECK`) -> `request_check`. Period is
//! `AppConfig::update_check_hours` (hours; config clamps 1..=168), re-read on every call
//! (`check_interval`); `due_for_check` allows one check per period (`LAST_CHECK`).
//! Switch `AppConfig::check_for_updates` (`System -> Check for Updates`, default on): off = no
//! check thread, no update row, nothing asked.
//! Switch `AppConfig::silent_auto_update` (`System -> Silent Auto-Update`, default off): a due
//! check that finds an update installs it silently only while `the_app_is_idle`; otherwise
//! `note_install_awaited` sets `AWAITING_INSTALL` and the tray's 1 s `TIMER_DUE` tick takes it
//! via `settle_the_owed_install`. Failures are silent; nothing of the user's is closed.
//! Answer to the row click (`ask`, `Answer`): `Auto` -> `install` (fetch + `/S /R`; failure box
//! `download_failed`); `Manual` -> `open_release_page`; `Cancel` -> nothing. `OFFER` drives the
//! row above `System` (`src/shell/tray/menus.rs`; portable label differs) and is never cleared.
//! Portable (`crate::paths::portable`): installer is not run; `install` opens the release page
//! where the portable zip is downloaded, silent paths do nothing.
//! Network: WinHTTP HTTPS (`WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY`) to `RELEASE_HOST`; installer
//! accepted only when the promised length matches, size >= `MIN_INSTALLER_BYTES`, and it starts
//! `MZ` (`fetch_installer_body`). Nothing here is on a hover path.
//!
//! Trust: HTTPS under the machine's certificate store and proxy settings (WinHTTP); the
//! arrived installer is verified by Content-Length + `MIN_INSTALLER_BYTES` + `MZ`, then run
//! `/S /R` (silent replace, relaunch) via `hand_off::run`. The app quits itself as it hands over
//! (`src/shell/tray/event_loop.rs` `ID_TRAY_UPDATE` / `WM_TRAY_UPDATE_INSTALLED`), so the
//! installer terminates a copy that is already leaving.

use crate::app::dialogs;
use crate::RUNNING;
use once_cell::sync::Lazy;
use std::ffi::c_void;
use std::fs::{self, File};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::HWND;
use windows::Win32::Networking::WinHttp::{
    WinHttpCloseHandle, WinHttpConnect, WinHttpOpen, WinHttpOpenRequest, WinHttpQueryDataAvailable,
    WinHttpQueryHeaders, WinHttpReadData, WinHttpReceiveResponse, WinHttpSendRequest,
    WinHttpSetTimeouts, WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY, WINHTTP_FLAG_SECURE,
    WINHTTP_QUERY_CONTENT_LENGTH, WINHTTP_QUERY_FLAG_NUMBER, WINHTTP_QUERY_FLAG_NUMBER64,
    WINHTTP_QUERY_STATUS_CODE,
};
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    MessageBoxW, SetWindowsHookExW, UnhookWindowsHookEx, IDNO, IDYES, MB_ICONINFORMATION,
    MB_ICONWARNING, MB_OK, MB_SETFOREGROUND, MB_YESNOCANCEL, WH_CBT,
};

/// GitHub release-asset addresses (no Releases API query: nothing to parse, no rate limit).
/// `LATEST_PATH/VERSION_ASSET` is GitHub's stable newest-release asset URL (redirects to the tag);
/// `installer_path` requests the installer from `RELEASE_PATH` under tag `v{version}`. Asset name
/// and tag contract shared with `.github/workflows/deploy.yml` ("Prepare update assets") and
/// checked by `.github/workflows/test-deploy.yml`.
const RELEASE_HOST: &str = "github.com";
const LATEST_PATH: &str = "/cosmokud/rust-hover-preview/releases/latest/download";
const RELEASE_PATH: &str = "/cosmokud/rust-hover-preview/releases/download";
const VERSION_ASSET: &str = "version.txt";

/// Release page opened by the `Manual` answer (`open_release_page`) and by a portable `Auto`:
/// `latest` without the asset path. Handed to `src/app/hand_off.rs::open` (desktop user's
/// browser); never fetched by this app.
const LATEST_PAGE: &str = "/cosmokud/rust-hover-preview/releases/latest";

/// Local file name the installer is written to under `installer_dir`; unrelated to the release
/// asset name (`installer_path`).
const INSTALLER_FILE: &str = "rust-hover-preview-setup.exe";

/// `User-Agent` for every WinHTTP request; GitHub refuses requests without one, and the version
/// tells this app apart from a browser in release statistics.
const USER_AGENT: &str = concat!("RustHoverPreview/", env!("CARGO_PKG_VERSION"));

/// Floor for `fetch_installer_body`: the smallest published installer is several MB, so a
/// truncated or tiny body is refused. UNIT: bytes.
const MIN_INSTALLER_BYTES: u64 = 256 * 1024;

const READ_CHUNK_BYTES: u32 = 64 * 1024;

/// Check period as `Duration`: `AppConfig::update_check_hours` read from `crate::CONFIG` on every
/// call, so a hand edit or `save` reaches the next check, not the next run (see `due_for_check`,
/// `src/shell/tray/ids.rs::TIMER_CHECK`). Poisoned `CONFIG` lock falls back to
/// `src/config/config/defaults.rs::DEFAULT_UPDATE_CHECK_HOURS` (6 h = `config.ini` default).
fn check_interval() -> Duration {
    let hours = crate::CONFIG
        .lock()
        .map(|config| config.update_check_hours)
        .unwrap_or(crate::config::config::DEFAULT_UPDATE_CHECK_HOURS);

    Duration::from_secs(hours.saturating_mul(60 * 60))
}

/// `check_interval` in milliseconds for `SetTimer(TIMER_CHECK, ...)` in
/// `src/shell/tray/event_loop.rs`. UNIT: ms; saturates to `u32::MAX` (~49.7 days) and can never
/// be 0, so an overflowing period is a rarer check, not a dead timer.
pub(crate) fn check_interval_ms() -> u32 {
    u32::try_from(check_interval().as_millis()).unwrap_or(u32::MAX)
}

/// Version of the newest release when newer than the running build, else `None`; cloned by
/// `available` for the update row above the `System` submenu (`src/shell/tray/menus.rs`). Set by
/// `check`; never cleared by an install, so the row stays clickable by hand.
static OFFER: Lazy<Mutex<Option<String>>> = Lazy::new(|| Mutex::new(None));

/// `Instant` of this run's last due check; `due_for_check` measures `check_interval` from it.
/// Process-lifetime: a fresh run has `None` and is due immediately (nothing persists across
/// runs).
static LAST_CHECK: Lazy<Mutex<Option<Instant>>> = Lazy::new(|| Mutex::new(None));

/// `true` while a check thread is alive; `request_check` swaps it so concurrent askers (run
/// start, menu open, timer) start only one thread.
static CHECKING: AtomicBool = AtomicBool::new(false);

/// Silent auto-update owed: a check found an update but `the_app_is_idle` was false (pin,
/// preview, menu, dialog, ...), or the switch was turned on over one. Taken by
/// `settle_the_owed_install` on the tray's 1 s `TIMER_DUE` tick (armed via
/// `note_install_awaited` -> `WM_TRAY_INSTALL_AWAITING`); cleared by `start_the_install`.
static AWAITING_INSTALL: AtomicBool = AtomicBool::new(false);

/// `true` while `start_the_install`'s worker is installing; a second caller returns at once
/// (two installers would each try to replace the app, and a MB download is not started twice).
static INSTALLING: AtomicBool = AtomicBool::new(false);

/// `true` from `note_a_menu_is_open(true)` to `note_a_menu_is_open(false)` around
/// `TrackPopupMenu` in `src/shell/tray/menus.rs::try_show_context_menu` (guard drops after
/// `TrackPopupMenu`, before the menu is destroyed). Part of `the_app_is_idle`: the row that
/// asked for the check must not vanish mid-click, and a menu is answered on the tray thread an
/// install ends.
static A_MENU_IS_OPEN: AtomicBool = AtomicBool::new(false);

/// Set the tray-menu-open flag (`A_MENU_IS_OPEN`); called by
/// `src/shell/tray/menus.rs::{try_show_context_menu, MenuOpenGuard}`.
pub(crate) fn note_a_menu_is_open(open: bool) {
    A_MENU_IS_OPEN.store(open, Ordering::Release);
}

/// Request a check without waiting for one; called from run start (`src/main.rs`), every tray
/// menu open (`src/shell/tray/menus.rs::try_show_context_menu`), and the tray's `TIMER_CHECK`
/// handler (`src/shell/tray/event_loop.rs`).
/// CONTRACT: returns without spawning when `AppConfig::check_for_updates` is false (default true,
/// `src/config/config/defaults.rs::DEFAULT_CHECK_FOR_UPDATES`) or a check is already running
/// (`CHECKING.swap(true)`); the worker clears `CHECKING` after `check()`.
pub(crate) fn request_check() {
    let enabled = crate::CONFIG
        .lock()
        .map(|config| config.check_for_updates)
        .unwrap_or(crate::config::config::DEFAULT_CHECK_FOR_UPDATES);
    if !enabled {
        return;
    }

    if CHECKING.swap(true, Ordering::SeqCst) {
        return;
    }

    std::thread::spawn(|| {
        check();
        CHECKING.store(false, Ordering::SeqCst);
    });
}

/// Whether no user-visible thing of this app is on screen: the gate for every unattended
/// install. True iff all eight `idle_with` arguments are false: `pin_up` = `the_pin_is_up()`;
/// `detached` = `is_detached() || has_active_detached_viewer_with(is_alive)`; `hold_journey` /
/// `hold_preview` = `HOLD_REGION_JOURNEY` / `HOLD_REGION_PREVIEW`; `engine_page` = `ENGINE_SHOWING`;
/// `dialog` = `dialogs::is_confirming()`; `tray_menu` = `A_MENU_IS_OPEN`; `pin_menu` =
/// `the_menu_window() != 0`. Menus count like windows because they are answered on the tray
/// thread an install ends. Callers: `check`, `settle_the_owed_install`,
/// `install_silently_in_background`. `is_alive` is `src/app/engine_processes.rs::is_running` in
/// production (injected for tests).
pub(crate) fn the_app_is_idle() -> bool {
    the_app_is_idle_with(crate::app::engine_processes::is_running)
}

fn the_app_is_idle_with(is_alive: impl Fn(u32) -> bool) -> bool {
    idle_with(
        crate::app::seam::the_pin_is_up(),
        crate::app::detach::is_detached()
            || crate::app::seam::has_active_detached_viewer_with(is_alive),
        crate::app::seam::HOLD_REGION_JOURNEY.get().is_some(),
        crate::app::seam::HOLD_REGION_PREVIEW.get().is_some(),
        crate::app::seam::ENGINE_SHOWING.load(Ordering::Acquire),
        crate::app::dialogs::is_confirming(),
        A_MENU_IS_OPEN.load(Ordering::Acquire),
        // Pin's menu window handle is published through the seam only while the panel is up;
        // `0` = never created / not showing (`the_menu_window` -> `PIN_MENU_HWND`).
        crate::app::seam::the_menu_window() != 0,
    )
}

/// Pure rule behind `the_app_is_idle`: true iff none of the eight readings hold. Split out so
/// tests can table-drive the gate without a desktop.
#[allow(clippy::too_many_arguments)] // One bool per thing the gate reads; a struct would be single-use.
fn idle_with(
    pin_up: bool,
    detached: bool,
    hold_journey: bool,
    hold_preview: bool,
    engine_page: bool,
    dialog: bool,
    tray_menu: bool,
    pin_menu: bool,
) -> bool {
    !(pin_up
        || detached
        || hold_journey
        || hold_preview
        || engine_page
        || dialog
        || tray_menu
        || pin_menu)
}

/// Cloned version on offer (`OFFER`), or `None`; `src/shell/tray/menus.rs` shows the update row
/// only while `AppConfig::check_for_updates` is true and this is `Some`. An install never
/// clears it.
pub(crate) fn available() -> Option<String> {
    OFFER.lock().ok().and_then(|offer| offer.clone())
}

/// The `Auto` answer (`src/shell/tray/event_loop.rs::ID_TRAY_UPDATE`): fetch and run the
/// installer for the version on offer; `true` iff the start call succeeded.
/// CONTRACT: `false` with no dialog when nothing is on offer; portable run opens the release
/// page (`open_release_page`) and returns `false`; otherwise a fetch/start failure shows
/// `download_failed` and returns `false`. The click path fetches the installer here — `check`
/// prefetches nothing — and runs `/S /R` (`run_installer`). Does not consult `the_app_is_idle`:
/// the click is the user's answer.
pub(crate) fn install() -> bool {
    let Some(version) = available() else {
        return false;
    };

    // Portable run: the NSIS installer (`installMode = "currentUser"`, `packaging/nsis/installer.nsi`)
    // installs under `%LOCALAPPDATA%`, not beside the exe, so it would leave the portable folder
    // on the older version. Answer with the release page, where the portable zip is downloaded
    // by hand.
    if crate::paths::portable() {
        open_release_page();
        return false;
    }

    let installed = run_installer(&version);
    if !installed {
        download_failed(&version);
    }

    installed
}

/// Unattended install: same fetch and `/S /R` installer as `install`, but silent on every failure
/// (offline, missing asset, start failure); `OFFER` stays set so the row remains clickable.
/// Runs on the thread `start_the_install` spawned; on success calls
/// `src/shell/tray/event_loop.rs::note_update_installed`, which posts `WM_TRAY_UPDATE_INSTALLED`
/// so the tray thread quits the app (`PostQuitMessage` only reaches the calling thread's queue,
/// and the tray thread owns the quit).
/// CONTRACT: every caller gated on `the_app_is_idle`, so nothing of the user's is on screen to be
/// closed by the app ending.
fn install_silently(version: &str) {
    // Portable run: update is a zip; no installer to run (it would install under `%LOCALAPPDATA%`).
    if crate::paths::portable() {
        return;
    }
    if run_installer(version) {
        crate::shell::tray::note_update_installed();
    }
}

/// Spawn the `install_silently` worker for `version` unless portable or already installing
/// (`INSTALLING` swap). ORDER: clears `AWAITING_INSTALL` before spawning (install is now happening,
/// not owed); the worker resets `INSTALLING` after `install_silently` returns, success or not.
/// GOTCHA: the portable / already-installing early return happens before the `AWAITING_INSTALL`
/// clear; a portable run leaves it set with no worker (and `settle_the_owed_install` keeps
/// answering true), while an already-installing call leaves the running worker's state alone.
fn start_the_install(version: &str) {
    if crate::paths::portable() || INSTALLING.swap(true, Ordering::SeqCst) {
        return;
    }

    AWAITING_INSTALL.store(false, Ordering::Release);

    let version = version.to_owned();
    std::thread::spawn(move || {
        install_silently(&version);
        INSTALLING.store(false, Ordering::SeqCst);
    });
}

/// Whether a silent install is owed (`AWAITING_INSTALL`): read by the tray to arm or kill the
/// `TIMER_DUE` tick (`src/shell/tray/event_loop.rs`).
pub(crate) fn awaiting_install() -> bool {
    AWAITING_INSTALL.load(Ordering::Acquire)
}

/// Mark a silent install owed (`AWAITING_INSTALL = true`); on the false->true edge only, calls
/// `crate::shell::tray::note_install_awaited`, which posts `WM_TRAY_INSTALL_AWAITING` so the
/// tray arms `TIMER_DUE` (1 s tick, `DUE_TICK_MS`) in `src/shell/tray/event_loop.rs`.
fn note_install_awaited() {
    if !AWAITING_INSTALL.swap(true, Ordering::AcqRel) {
        crate::shell::tray::note_install_awaited();
    }
}

/// Take an owed install once the screen is idle: called every second by the tray's `TIMER_DUE`
/// tick and once at tray start (`src/shell/tray/event_loop.rs`).
/// ORDER: fast path is one atomic load of `AWAITING_INSTALL` (false -> return false). If
/// `AppConfig::silent_auto_update` was turned off since the check (or `CONFIG` lock poisoned),
/// clears `AWAITING_INSTALL` and returns false. If no version is on offer or `!the_app_is_idle`,
/// returns false leaving it owed. Otherwise calls `start_the_install` and returns true —
/// `start_the_install` may still decline (portable / already installing).
pub(crate) fn settle_the_owed_install() -> bool {
    if !AWAITING_INSTALL.load(Ordering::Acquire) {
        return false;
    }

    let asked = crate::CONFIG
        .lock()
        .is_ok_and(|config| config.silent_auto_update);
    if !asked {
        AWAITING_INSTALL.store(false, Ordering::Release);
        return false;
    }

    let Some(version) = available() else {
        return false;
    };

    if !the_app_is_idle() {
        return false;
    }

    start_the_install(&version);
    true
}

/// Called when `System -> Silent Auto-Update` is switched on
/// (`src/shell/tray/commands/toggles.rs::toggle_silent_auto_update`): put an already offered
/// update on now instead of waiting for the next check. Starts it (`start_the_install`) when
/// `the_app_is_idle`; otherwise records it owed (`note_install_awaited`) for `TIMER_DUE`. No-op
/// when `available()` is `None`.
pub(crate) fn install_silently_in_background() {
    let Some(version) = available() else {
        return;
    };

    if the_app_is_idle() {
        start_the_install(&version);
    } else {
        note_install_awaited();
    }
}

/// Fetch the installer for `version` (`fetch_installer`) and start it with
/// `src/app/hand_off.rs::run(installer, "/S /R")`; `true` iff the start call succeeded (not
/// install completion). `/S` = NSIS silent switch; `/R` (read only in silent/passive mode,
/// `packaging/nsis/installer.nsi::.onInstSuccess`) relaunches the app after replacement.
/// Callers: `install` (reports false to the user via `download_failed`) and `install_silently`
/// (silent on false).
fn run_installer(version: &str) -> bool {
    let Some(installer) = fetch_installer(version) else {
        return false;
    };

    // GOTCHA: the update installer is a hand-off; `hand_off::run` starts it with the desktop
    // user's Shell token when elevated (`through_the_shell()`), else via `hidden_command`. It
    // must not inherit an elevated token: it replaces the app in this user's folder, and an
    // elevated installer would write an installation for the administrator, not this user.
    match installer.to_str() {
        Some(installer) => crate::app::hand_off::run(installer, "/S /R"),
        None => false,
    }
}

/// The `Manual` answer (and portable `Auto`): open `https://{RELEASE_HOST}{LATEST_PAGE}` in the
/// desktop user's browser; nothing is fetched or run here, so the app stays as it was.
pub(crate) fn open_release_page() {
    // Through `src/app/hand_off.rs::open`: Shell-token path when elevated (`through_the_shell()`),
    // so the page opens in the desktop user's own browser rather than an administrator's; else
    // `ShellExecuteExW`.
    crate::app::hand_off::open(&format!("https://{RELEASE_HOST}{LATEST_PAGE}"), None);
}

/// What the click on the update row resolves to. `ask` maps `MessageBoxW` answers: `IDYES` ->
/// `Auto`, `IDNO` -> `Manual`, anything else (Cancel/close) -> `Cancel`.
pub(crate) enum Answer {
    /// Download and run the installer (`install`).
    Auto,
    /// Open the release page in the browser (`open_release_page`).
    Manual,
    /// Do nothing; the menu closes as usual.
    Cancel,
}

/// Ask the three-way update question; returns `Answer`, or `Cancel` immediately without a
/// dialog when `available()` is `None`.
/// ORDER: `dialogs::set_button_names(auto, manual)` -> `dialogs::begin()` -> install `WH_CBT`
/// hook (`src/app/dialogs.rs::hook` renames `IDYES`/`IDNO`; `IDCANCEL` keeps its platform label)
/// -> `MessageBoxW(MB_YESNOCANCEL | MB_ICONINFORMATION | MB_SETFOREGROUND)` -> unhook ->
/// `dialogs::end()`.
/// Ownerless (`HWND::default()`) + `MB_SETFOREGROUND` because the tray window is a hidden
/// `WS_POPUP` with no on-screen place to centre over. Caption literal duplicates
/// `src/app/dialogs.rs::CAPTION`. Caller:
/// `src/shell/tray/event_loop.rs` `ID_TRAY_UPDATE`; `download_failed` is only reached past `Auto`.
pub(crate) fn ask() -> Answer {
    let Some(version) = available() else {
        return Answer::Cancel;
    };

    let caption = wide("Rust Hover Preview");
    let text = wide(&crate::lang::trf!("dialog.update.ask", version => version));

    dialogs::set_button_names(
        &crate::lang::tr!("dialog.update.auto"),
        &crate::lang::tr!("dialog.update.manual"),
    );
    dialogs::begin();

    let hook =
        unsafe { SetWindowsHookExW(WH_CBT, Some(dialogs::hook), None, GetCurrentThreadId()) };

    let answer = unsafe {
        MessageBoxW(
            HWND::default(),
            PCWSTR(text.as_ptr()),
            PCWSTR(caption.as_ptr()),
            MB_YESNOCANCEL | MB_ICONINFORMATION | MB_SETFOREGROUND,
        )
    };

    if let Ok(hook) = hook {
        unsafe {
            let _ = UnhookWindowsHookEx(hook);
        }
    }

    dialogs::end();

    if answer == IDYES {
        Answer::Auto
    } else if answer == IDNO {
        Answer::Manual
    } else {
        Answer::Cancel
    }
}

/// Failure box for the `Auto` path: `install` calls it when `run_installer` could not fetch or
/// start the installer (`dialog.update.download_failed`, version interpolated); `OFFER` stays
/// set so the row remains clickable.
/// GOTCHA: calls `MessageBoxW` directly without `dialogs::begin`/`end`, so
/// `dialogs::is_confirming()` stays false and the tray menu gate does not cover it; caption is a
/// hardcoded literal rather than `src/app/dialogs.rs::CAPTION`. `MB_OK | MB_ICONWARNING |
/// MB_SETFOREGROUND`, ownerless.
fn download_failed(version: &str) {
    let caption = wide("Rust Hover Preview");
    let text = wide(&crate::lang::trf!(
        "dialog.update.download_failed",
        version => version
    ));

    unsafe {
        MessageBoxW(
            HWND::default(),
            PCWSTR(text.as_ptr()),
            PCWSTR(caption.as_ptr()),
            MB_OK | MB_ICONWARNING | MB_SETFOREGROUND,
        );
    }
}

/// One due check: read `version.txt` (`newer_release`), store an offer in `OFFER`, optionally
/// start a silent install, then record `LAST_CHECK`.
/// ORDER: `due_for_check()` gate first (not due -> return without touching `LAST_CHECK`);
/// `LAST_CHECK` is set after the request however it ended, so the next menu open inside the
/// period does not re-ask.
fn check() {
    if !due_for_check() {
        return;
    }

    // Check yields only a version; the installer is fetched by `install` on click or by the
    // silent path below. With `AppConfig::silent_auto_update` on: install immediately where
    // `the_app_is_idle`, else record owed (`AWAITING_INSTALL`) for the tray's `TIMER_DUE` tick.
    if let Some(version) = newer_release() {
        if let Ok(mut offer) = OFFER.lock() {
            *offer = Some(version.clone());
        }

        if crate::CONFIG
            .lock()
            .is_ok_and(|config| config.silent_auto_update)
        {
            if the_app_is_idle() {
                start_the_install(&version);
            } else {
                note_install_awaited();
            }
        }
    }

    // Recorded however this check ended (found, up to date, offline, 404): all are checks made,
    // and re-asking on the next menu open is the spam the period prevents.
    if let Ok(mut last) = LAST_CHECK.lock() {
        *last = Some(Instant::now());
    }
}

/// Read `version.txt` from `releases/latest/download` (cap 4 KiB) and return the trimmed body
/// iff `is_newer` than `CARGO_PKG_VERSION`; `None` otherwise.
/// CONTRACT: `None` for non-200/network failure, body > 4 KiB, non-UTF-8 body, or unparseable /
/// not-newer version — all mean no update row.
fn newer_release() -> Option<String> {
    let body =
        request(RELEASE_HOST, &format!("{LATEST_PATH}/{VERSION_ASSET}"))?.read_all(4 * 1024)?;
    let text = String::from_utf8(body).ok()?;
    let version = text.trim();

    is_newer(version, env!("CARGO_PKG_VERSION")).then(|| version.to_owned())
}

/// Whether `published` is a release to offer against `running`: `published` parses and is
/// greater than the running base release, or equal to it while the running build has a
/// pre-release suffix (`-...`).
/// GOTCHA: a suffix on `running` is not parsed — it sets `pre_release = true` and only the base
/// release is compared (`0.3.4-rc.1` -> `(0, 3, 4)` pre-release), so `0.3.4` and later are offered
/// (ends the pre-release cycle back on stable) and `0.3.3` is not (no step backwards). A
/// published pre-release tag fails `parse_version` and is never offered. An unparseable `running`
/// falls back to base `(0, 0, 0)` (with `pre_release` = contains `-`), so any published version
/// above `0.0.0` is offered.
fn is_newer(published: &str, running: &str) -> bool {
    let Some(published) = parse_version(published) else {
        return false;
    };

    let (release, pre_release) = match running.split_once('-') {
        Some((release, _)) => (parse_version(release).unwrap_or((0, 0, 0)), true),
        None => (parse_version(running).unwrap_or((0, 0, 0)), false),
    };

    published > release || (published == release && pre_release)
}

/// Release asset URL path for `version`'s installer: tag `v{version}` (the version read from
/// `version.txt`, not the running build's) and packager asset name
/// `rust-hover-preview_{version}_x64-setup.exe`. CONTRACT shared with
/// `.github/workflows/deploy.yml` ("Prepare update assets" / release upload) and checked by
/// `.github/workflows/test-deploy.yml`. A missing asset is HTTP 404 -> `request` returns `None`
/// -> `fetch_installer` / `run_installer` false -> `download_failed` on a click (silent on the
/// silent path).
fn installer_path(version: &str) -> String {
    format!("{RELEASE_PATH}/v{version}/rust-hover-preview_{version}_x64-setup.exe")
}

/// Download the installer for `version` into `installer_dir()/INSTALLER_FILE`; returns the path
/// only on success. Creates the temp folder; removes a failed/partial file so a later click
/// cannot pick it up.
fn fetch_installer(version: &str) -> Option<PathBuf> {
    let directory = installer_dir();
    fs::create_dir_all(&directory).ok()?;

    let installer = directory.join(INSTALLER_FILE);

    if fetch_installer_body(&installer, version).is_none() {
        // Failed body = file that will never be run; remove it so the next click cannot find it.
        let _ = fs::remove_file(&installer);
        return None;
    }

    Some(installer)
}

/// Write the response body to `path` and return bytes written iff it is a whole installer:
/// `read_into` enforces the promised `Content-Length` (when sent) and aborts if `RUNNING` turns
/// false; then require `written >= MIN_INSTALLER_BYTES` and `starts_with_mz(path)`.
/// CONTRACT: `None` on create/request/read/write/flush failure, short or over-long body,
/// too-small body, or non-`MZ` body (e.g. an HTML page served with 200). A missing asset is 404
/// rejected in `request` before any body is read.
fn fetch_installer_body(path: &Path, version: &str) -> Option<u64> {
    let mut file = File::create(path).ok()?;
    let written = request(RELEASE_HOST, &installer_path(version))?.read_into(&mut file)?;
    file.flush().ok()?;

    (written >= MIN_INSTALLER_BYTES && starts_with_mz(path)).then_some(written)
}

/// Temp folder for the installer: `<temp>\rust-hover-preview`, the same folder as
/// `src/engines/document_cache.rs::temp_folder` (page renders in flight).
/// `src/engines/document_cache.rs::discard_leftovers` (called at tray start from
/// `src/main.rs`) deletes every file in it, so an installer left by a run is swept with the
/// pages.
fn installer_dir() -> PathBuf {
    std::env::temp_dir().join("rust-hover-preview")
}

/// Whether `check_interval` has elapsed since `LAST_CHECK` (`true` when no check is recorded —
/// every fresh run — or the `LAST_CHECK` lock is poisoned). Measured from when the last check
/// finished, whether it found, missed, or failed.
fn due_for_check() -> bool {
    LAST_CHECK
        .lock()
        .ok()
        .and_then(|last| *last)
        .is_none_or(|last| last.elapsed() >= check_interval())
}

/// Parse `[v]MAJOR.MINOR.PATCH` -> `Some((major, minor, patch))`: trimmed, one optional leading
/// `v`, exactly three dot-separated `u32` parts. Anything else (suffix, missing/extra part,
/// non-numeric, empty) -> `None`, which `is_newer` reads as "no update".
fn parse_version(text: &str) -> Option<(u32, u32, u32)> {
    let text = text.trim();
    let text = text.strip_prefix('v').unwrap_or(text);

    let mut parts = text.split('.');
    let major = parts.next()?.parse().ok()?;
    let minor = parts.next()?.parse().ok()?;
    let patch = parts.next()?.parse().ok()?;

    parts.next().is_none().then_some((major, minor, patch))
}

/// Whether the file's first two bytes are `MZ` (the prefix of every Windows PE). Not a
/// signature check — trust comes from HTTPS to this repository's own release — it only rejects
/// a non-executable body such as an HTML page served with 200.
fn starts_with_mz(path: &Path) -> bool {
    let mut signature = [0u8; 2];
    File::open(path)
        .and_then(|mut file| file.read_exact(&mut signature))
        .is_ok()
        && &signature == b"MZ"
}

fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Owned WinHTTP handle (`HINTERNET` as raw pointer), closed by `WinHttpCloseHandle` on drop;
/// `Handle::new` returns `None` for a null return. `request` opens session -> connect -> request
/// in that order, so an early `?` drops the earlier handles and nothing leaks.
struct Handle(*mut c_void);

impl Handle {
    fn new(raw: *mut c_void) -> Option<Self> {
        (!raw.is_null()).then_some(Handle(raw))
    }
}

impl Drop for Handle {
    fn drop(&mut self) {
        unsafe {
            let _ = WinHttpCloseHandle(self.0);
        }
    }
}

/// A received HTTP 200 response ready to read: request handle, its parent handles, and
/// `Content-Length` as `u64` when the server sent a readable one (`None` otherwise).
///
/// INVARIANT: field order is drop order (Rust drops struct fields top to bottom): `request`
/// closes before `_connect` before `_session`. A connection or session closed while the request
/// under it is still read fails the read (e.g. `ERROR_WINHTTP_CONNECTION_ERROR`).
struct Reply {
    request: Handle,
    _connect: Handle,
    _session: Handle,
    length: Option<u64>,
}

/// Issue `GET https://{host}{path}` over WinHTTP with automatic proxy and HTTPS; return the
/// response only on HTTP 200. Redirects (how `releases/latest/download/*` reaches the release)
/// are followed by WinHTTP; any non-200 (e.g. 404 for a missing asset) returns `None`, not an
/// error. `length` is `Content-Length` when queryable (`WINHTTP_QUERY_FLAG_NUMBER64`).
/// GOTCHA: `WinHttpSetTimeouts` result is ignored; on failure WinHTTP defaults stay.
fn request(host: &str, path: &str) -> Option<Reply> {
    let agent = wide(USER_AGENT);
    let host = wide(host);
    let target = wide(path);

    unsafe {
        // AUTOMATIC_PROXY: the user's Windows proxy settings (PAC / auto-detect included), not
        // the machine-wide WinHTTP proxy an explicit proxy config would name.
        let session = Handle::new(WinHttpOpen(
            PCWSTR(agent.as_ptr()),
            WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY,
            PCWSTR::null(),
            PCWSTR::null(),
            0,
        ))?;

        // UNIT: ms (resolve, connect, send, receive). A slow check is abandoned at these bounds;
        // `check` records `LAST_CHECK` either way, so the next due check retries.
        let _ = WinHttpSetTimeouts(session.0, 5_000, 5_000, 5_000, 10_000);

        let connect = Handle::new(WinHttpConnect(session.0, PCWSTR(host.as_ptr()), 443, 0))?;

        let request = Handle::new(WinHttpOpenRequest(
            connect.0,
            w!("GET"),
            PCWSTR(target.as_ptr()),
            PCWSTR::null(),
            PCWSTR::null(),
            std::ptr::null(),
            WINHTTP_FLAG_SECURE,
        ))?;

        WinHttpSendRequest(request.0, None, None, 0, 0, 0).ok()?;
        WinHttpReceiveResponse(request.0, std::ptr::null_mut()).ok()?;

        let mut status = 0u32;
        let mut size = std::mem::size_of::<u32>() as u32;
        let mut index = 0u32;
        WinHttpQueryHeaders(
            request.0,
            WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
            PCWSTR::null(),
            Some(&mut status as *mut u32 as *mut c_void),
            &mut size,
            &mut index,
        )
        .ok()?;

        if status != 200 {
            return None;
        }

        let mut length = 0u64;
        let mut size = std::mem::size_of::<u64>() as u32;
        let mut index = 0u32;
        let length = WinHttpQueryHeaders(
            request.0,
            WINHTTP_QUERY_CONTENT_LENGTH | WINHTTP_QUERY_FLAG_NUMBER64,
            PCWSTR::null(),
            Some(&mut length as *mut u64 as *mut c_void),
            &mut size,
            &mut index,
        )
        .is_ok()
        .then_some(length);

        Some(Reply {
            request,
            _connect: connect,
            _session: session,
            length,
        })
    }
}

impl Reply {
    /// Read the whole body into `Vec<u8>` iff it stays within `cap` bytes, else `None`; reads in
    /// 4 KiB chunks and aborts as soon as `body.len() + read > cap`. Only production use is
    /// `newer_release` on `version.txt` with `4 * 1024`.
    fn read_all(&self, cap: usize) -> Option<Vec<u8>> {
        let mut body = Vec::new();
        let mut chunk = vec![0u8; 4 * 1024];

        loop {
            let read = self.read_chunk(&mut chunk)?;

            if read == 0 {
                return Some(body);
            }

            if body.len() + read > cap {
                return None;
            }

            body.extend_from_slice(&chunk[..read]);
        }
    }

    /// Write the whole body to `file` and return bytes written; `None` on read/write error, when
    /// `RUNNING` turns false mid-download (`src/main.rs::RUNNING`), or when a promised
    /// `Content-Length` differs from the byte count (short or long body).
    fn read_into(&self, file: &mut File) -> Option<u64> {
        let mut written = 0u64;
        let mut chunk = vec![0u8; READ_CHUNK_BYTES as usize];

        loop {
            // The app may be quitting: stop reading a multi-MB download once `RUNNING` is false.
            if !RUNNING.load(Ordering::Acquire) {
                return None;
            }

            let read = self.read_chunk(&mut chunk)?;

            if read == 0 {
                break;
            }

            file.write_all(&chunk[..read]).ok()?;
            written += read as u64;
        }

        match self.length {
            Some(length) if length != written => None,
            _ => Some(written),
        }
    }

    /// Read up to one chunk of body data, waiting for data when none is buffered; `Some(0)` when
    /// `WinHttpQueryDataAvailable` reports 0 bytes (finished body), which ends the read loops.
    fn read_chunk(&self, chunk: &mut [u8]) -> Option<usize> {
        let mut available = 0u32;

        unsafe {
            WinHttpQueryDataAvailable(self.request.0, &mut available).ok()?;

            if available == 0 {
                return Some(0);
            }

            let mut read = 0u32;
            let wanted = available.min(chunk.len() as u32);

            WinHttpReadData(
                self.request.0,
                chunk.as_mut_ptr() as *mut c_void,
                wanted,
                &mut read,
            )
            .ok()?;

            Some(read as usize)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_version_is_the_three_numbers_it_is_made_of() {
        assert_eq!(parse_version("0.2.14"), Some((0, 2, 14)));
        assert_eq!(parse_version("v0.3.0"), Some((0, 3, 0)));
        assert_eq!(parse_version(" 1.10.2\n"), Some((1, 10, 2)));
        assert!(parse_version(env!("CARGO_PKG_VERSION")).is_some());
    }

    #[test]
    fn anything_else_is_not_a_version() {
        assert_eq!(parse_version("0.3"), None);
        assert_eq!(parse_version("0.3.0-beta"), None);
        assert_eq!(parse_version("main"), None);
        assert_eq!(parse_version(""), None);
        assert_eq!(parse_version("v"), None);
    }

    #[test]
    fn a_release_is_newer_only_when_it_is() {
        let newer = |published: &str| parse_version(published) > parse_version("0.2.14");

        assert!(newer("0.2.15"));
        assert!(newer("0.3.0"));
        assert!(newer("1.0.0"));
        assert!(!newer("0.2.14"));
        assert!(!newer("0.2.13"));
    }

    /// `idle_with` is the OR-gate of eight readings: all false -> true; each reading alone ->
    /// false; all true / mixed -> false.
    #[test]
    fn the_gate_holds_for_every_one_of_the_eight_things_on_screen() {
        let things = [
            "pin",
            "detached",
            "journey",
            "preview",
            "engine",
            "dialog",
            "tray menu",
            "pin menu",
        ];

        assert!(idle_with(
            false, false, false, false, false, false, false, false
        ));

        for (idx, thing) in things.iter().enumerate() {
            let mut readings = [false; 8];
            readings[idx] = true;
            assert!(
                !idle_with(
                    readings[0],
                    readings[1],
                    readings[2],
                    readings[3],
                    readings[4],
                    readings[5],
                    readings[6],
                    readings[7]
                ),
                "{thing} on its own must hold the install"
            );
        }

        assert!(!idle_with(true, true, true, true, true, true, true, true));
        assert!(!idle_with(
            false, false, false, true, false, true, false, false
        ));
    }

    #[test]
    fn detached_viewer_recorded_over_seam_blocks_silent_update_idle_gate() {
        // Synthetic PID avoids colliding with the test binary's own PID in parallel tests.
        const DETACHED_PID: u32 = 777_777;
        crate::app::seam::note_a_detached_viewer(DETACHED_PID);
        assert!(crate::app::seam::has_active_detached_viewer_with(|pid| {
            pid == DETACHED_PID
        }));
        assert!(!the_app_is_idle_with(|pid| pid == DETACHED_PID));
        crate::app::seam::clear_detached_viewer_for_test(DETACHED_PID);
        assert!(!crate::app::seam::has_active_detached_viewer_with(|pid| {
            pid == DETACHED_PID
        }));
    }

    /// Default `CONFIG.update_check_hours` is `DEFAULT_UPDATE_CHECK_HOURS` (6) and
    /// `check_interval` / `check_interval_ms` derive 6 h / 21_600_000 ms from it.
    #[test]
    fn the_period_a_check_waits_is_the_interval_the_file_names() {
        // `crate::CONFIG` is process-global; with an untouched config the held period is the
        // default, the same value the tray's timer is armed with.
        assert_eq!(
            crate::CONFIG
                .lock()
                .map(|config| config.update_check_hours)
                .unwrap_or(crate::config::config::DEFAULT_UPDATE_CHECK_HOURS),
            crate::config::config::DEFAULT_UPDATE_CHECK_HOURS
        );
        assert_eq!(check_interval(), Duration::from_secs(6 * 60 * 60));
        assert_eq!(check_interval_ms(), 6 * 60 * 60 * 1000);
    }

    /// `is_newer` on a pre-release build `0.3.4-rc.1`: base `0.3.4` is treated as pre-release, so
    /// `0.3.4` and `0.3.5` are offered and `0.3.3` is not; stable `0.3.4` is not newer than
    /// `0.3.4`; unparseable `main` compares as older, so `0.3.4` is offered.
    #[test]
    fn a_pre_release_build_is_brought_back_onto_the_release_it_names() {
        assert!(is_newer("0.3.4", "0.3.4-rc.1"));
        assert!(is_newer("0.3.5", "0.3.4-rc.1"));
        assert!(!is_newer("0.3.3", "0.3.4-rc.1"));
        assert!(!is_newer("0.3.4-rc.2", "0.3.4-rc.1"));

        assert!(!is_newer("0.3.4", "0.3.4"));
        assert!(is_newer("0.3.4", "main"));
    }

    /// `installer_path` pins tag `v{version}` and asset name
    /// `rust-hover-preview_{version}_x64-setup.exe`; `.github/workflows/deploy.yml` publishes that
    /// exact asset name and no second copy of the installer.
    #[test]
    fn the_installer_is_addressed_by_the_release_and_its_own_name() {
        assert_eq!(
            installer_path("0.3.0"),
            "/cosmokud/rust-hover-preview/releases/download/v0.3.0/\
             rust-hover-preview_0.3.0_x64-setup.exe"
        );
    }

    /// Ignored network test: `request` over HTTPS follows GitHub's redirect for
    /// `releases/latest` and gets 200. Run by hand: `cargo test -- --ignored`.
    #[test]
    #[ignore = "asks the network"]
    fn a_release_page_answers() {
        assert!(request(RELEASE_HOST, "/cosmokud/rust-hover-preview/releases/latest").is_some());
    }

    /// Ignored network test: if `version.txt` is served, its body parses as a version. `None`
    /// (release predates the workflow asset, or offline) passes: the app reads both as "no
    /// update".
    #[test]
    #[ignore = "asks the network"]
    fn the_published_version_is_a_version() {
        let body = request(RELEASE_HOST, &format!("{LATEST_PATH}/{VERSION_ASSET}"))
            .and_then(|reply| reply.read_all(4 * 1024));

        if let Some(body) = body {
            let text = String::from_utf8_lossy(&body);
            assert!(
                parse_version(&text).is_some(),
                "published version: {text:?}"
            );
        }
    }

    /// Ignored network test: `read_into` delivers a multi-read body whole and matching its
    /// promised length, using this repo's `Cargo.toml` on `raw.githubusercontent.com` (different
    /// host, > 1 KiB) as the installer stand-in.
    #[test]
    #[ignore = "asks the network"]
    fn a_body_arrives_whole() {
        let reply = request(
            "raw.githubusercontent.com",
            "/cosmokud/rust-hover-preview/main/Cargo.toml",
        )
        .expect("the manifest should be there");

        let path = std::env::temp_dir().join("rust-hover-preview-update-probe.toml");
        let mut file = File::create(&path).unwrap();
        let written = reply
            .read_into(&mut file)
            .expect("the body should arrive whole");
        drop(file);

        let body = fs::read_to_string(&path).unwrap();
        let _ = fs::remove_file(&path);

        assert!(written > 1024, "written: {written}");
        assert!(body.contains("rust-hover-preview"), "body: {body:.80}");
    }
}
