use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::Duration;

use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2, COREWEBVIEW2_COLOR};
use windows::core::{w, Interface};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::UI::WindowsAndMessaging::{
    DefWindowProcW, WM_MOUSEACTIVATE, WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW,
    WS_EX_TOPMOST, WS_EX_TRANSPARENT,
};

use super::api::{RUNNING_DOCUMENT, WEBVIEW_CLASS};

use crate::app::engine_processes;
use crate::config::config::TransparentBackground;
use crate::engines::webview_host::{self, Area};

/// Create the engine's host popup (`webview_host::create_host_window`: `WS_POPUP`, no
/// `WS_VISIBLE`, hidden until shown) with `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST`,
/// class `WEBVIEW_CLASS`, 1x1 at (0,0), no owner.
/// CONTRACT: `WS_EX_NOACTIVATE` here is only the initial refusal; `Host::put_the_page_style` in
/// `src/engines/webview_preview/host.rs` recomputes the ex-style per document via `ex_style_for`
/// (off for a running HTML page, on otherwise).
pub(super) fn create_host_window() -> Option<HWND> {
    webview_host::create_host_window(
        WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST,
        WEBVIEW_CLASS,
        w!("Rust Hover Preview"),
        Area {
            x: 0,
            y: 0,
            width: 1,
            height: 1,
        },
        None,
    )
}

pub(super) fn register_class() {
    static REGISTERED: AtomicBool = AtomicBool::new(false);
    webview_host::register_host_class(&REGISTERED, WEBVIEW_CLASS, Some(window_proc));
}

/// Host window procedure: answers `WM_MOUSEACTIVATE` with
/// `mouse_activate_answers(RUNNING_DOCUMENT)` (Acquire), everything else to `DefWindowProcW`.
/// `RUNNING_DOCUMENT` is stored as `page_runs(path)` by `Host::show`
/// (`src/engines/webview_preview/host.rs`); only a running HTML page may be activated on click.
extern "system" fn window_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if message == WM_MOUSEACTIVATE {
        return mouse_activate_answers(RUNNING_DOCUMENT.load(Ordering::Acquire));
    }

    unsafe { DefWindowProcW(hwnd, message, wparam, lparam) }
}

/// `WM_MOUSEACTIVATE` answer for the engine window given `runs` (a running HTML page).
/// CONTRACT: `MA_ACTIVATE` (1) when `runs`, else `MA_NOACTIVATE` (3).
/// WHY: a looked-at document/specimen never takes focus on click (the caret stays in Explorer);
/// a running HTML page is a program and must be reachable by keyboard. Showing never activates
/// either way: `WebView2Host::show_window` (`src/engines/webview_host.rs`) uses
/// `SW_SHOWNOACTIVATE`.
pub(super) fn mouse_activate_answers(runs: bool) -> LRESULT {
    const MA_ACTIVATE: LRESULT = LRESULT(1);
    const MA_NOACTIVATE: LRESULT = LRESULT(3);

    if runs {
        MA_ACTIVATE
    } else {
        MA_NOACTIVATE
    }
}

/// Extended style for the document on screen: `WS_EX_NOACTIVATE` removed when `runs`, set
/// otherwise; `WS_EX_LAYERED | WS_EX_TRANSPARENT` added when `source` (the pin's thumbnail
/// picture), removed otherwise. All other bits are left untouched (`WS_EX_TOOLWINDOW` /
/// `WS_EX_TOPMOST` from `create_host_window` stay).
/// WHY: `WS_EX_NOACTIVATE` refuses activation by anything, clicks included, so it must be off
/// for a running page before `WM_MOUSEACTIVATE` can answer `MA_ACTIVATE`. Re-applied on every
/// show and placement (`Host::put_the_page_style`, `src/engines/webview_preview/host.rs`), so the
/// allowance is removed again for the next looked-at document.
/// CONTRACT: `source` is never a running page (`Host::the_page_is_a_source`:
/// `pinned() && !page_runs(path)`). `WS_EX_LAYERED` at alpha `SOURCE_ALPHA` keeps the Shell
/// drawing the thumbnail while nothing reaches the screen; `WS_EX_TRANSPARENT` lets presses fall
/// through to the pin. XREF: the film road's pair is
/// `src/ui/preview_window/pin_film_thumbnail.rs::source_ex_style`.
pub(super) fn ex_style_for(style: isize, runs: bool, source: bool) -> isize {
    let noactivate = WS_EX_NOACTIVATE.0 as isize;
    let invisible = WS_EX_LAYERED.0 as isize | WS_EX_TRANSPARENT.0 as isize;

    let style = if runs {
        style & !noactivate
    } else {
        style | noactivate
    };

    if source {
        style | invisible
    } else {
        style & !invisible
    }
}

/// Alpha a pin's source window is composited at (`SetLayeredWindowAttributes` in
/// `Host::put_the_page_style`, `src/engines/webview_preview/host.rs`).
/// UNIT: 1 of 255 — lowest nonzero alpha; keeps the Shell drawing the thumbnail while nothing of
/// the window reaches the screen. Same value for the same reason as
/// `src/ui/preview_window/pin_film_thumbnail.rs::INVISIBLE_ALPHA`.
pub(super) const SOURCE_ALPHA: u8 = 1;

/// Per-run WebView2 user data folder: `profile_root()/<std::process::id()>`, or the folder named
/// by `RHP_WEBVIEW_PROFILE` when set (probes run beside a live app without sharing its folder).
/// WHY per run: one user data folder supports one browser at a time; pointing a second
/// environment at a folder a live browser holds fails (WebView2 `ERROR_INVALID_STATE`), and the
/// holder can be a zombie browser left by a crashed run, alive indefinitely. A per-run folder
/// cannot be blocked by any earlier browser; a leftover only costs disk space and is swept at the
/// next start (`clear_stale_profiles`).
/// CONTRACT: under the local profile (`profile_root`: portable `data_root()/webview` or
/// `data_local_dir()/rust-hover-preview/webview`), never roamed.
pub(super) fn user_data_folder() -> PathBuf {
    if let Some(folder) = std::env::var_os("RHP_WEBVIEW_PROFILE") {
        return PathBuf::from(folder);
    }

    profile_root().join(std::process::id().to_string())
}

/// Run pids that left a folder under `profile_root()`, via `engine_processes::stale_run_pids`:
/// leading number of each folder name (`<pid>`, `<pid>-pin-<n>`), own pid excluded, unparsable
/// names ignored, sorted + deduped.
/// Caller: `src/main.rs` startup sweep -> `engine_processes::end_browsers_started_by(pid)` (ends
/// browser children only when the run is not confirmed live). Reaches browsers left by a version
/// that wrote no state record; called before this run creates any profile folder.
pub(crate) fn stale_profile_pids() -> Vec<u32> {
    engine_processes::stale_run_pids(&profile_root())
}

/// Profile folder for a pin's PDF viewer instance: `profile_root()/<pid>-pin-<instance>`.
/// WHY its own folder: one folder is one browser at a time, and the hover engine already holds
/// `<pid>` (`user_data_folder`); `src/engines/pdf_viewer.rs` creates one per viewer instance.
/// CONTRACT: leading `<pid>` before `-` is the run pid, so `stale_profile_pids` /
/// `clear_stale_profiles_in` sweep it on the same terms as `<pid>`.
pub(crate) fn a_pins_profile_folder(instance: u32) -> PathBuf {
    profile_root().join(format!("{}-pin-{instance}", std::process::id()))
}

/// Root of all per-run profile folders.
/// CONTRACT: `#[cfg(test)]` builds use `test_folder()` (per-test-process temp dir), never the
/// machine's real root; non-test builds use `crate::paths::data_root()/webview` when a portable
/// `.portable` marker exists beside the exe, else
/// `BaseDirs::data_local_dir()/rust-hover-preview/webview`, else `std::env::temp_dir()`.
fn profile_root() -> PathBuf {
    #[cfg(test)]
    {
        test_folder()
    }

    #[cfg(not(test))]
    match crate::paths::data_root() {
        Some(portable) => portable.join("webview"),
        None => directories::BaseDirs::new()
            .map(|dirs| {
                dirs.data_local_dir()
                    .join("rust-hover-preview")
                    .join("webview")
            })
            .unwrap_or_else(std::env::temp_dir),
    }
}

/// Per-test-process profile root: `<temp>/rust-hover-preview-tests-<pid>/webview`; never the
/// machine's real root.
#[cfg(test)]
fn test_folder() -> PathBuf {
    std::env::temp_dir()
        .join(format!("rust-hover-preview-tests-{}", std::process::id()))
        .join("webview")
}

/// Startup sweep of dead runs' profile folders under `profile_root()`, using
/// `engine_processes::is_running` as the liveness answer.
/// Caller: `src/main.rs` housekeeping thread, started after `app::viewer::begin_the_viewer()` so
/// a newly begun viewer's folder (its own pid) reads live and is skipped.
/// GOTCHA: never removes a folder named for a live pid, even when that pid is not this tray's —
/// a viewer process keeps its profile under its own pid. A folder still locked by a browser fails
/// to remove and the error is ignored (`let _ = remove_dir_all`), left for the next start.
pub(crate) fn clear_stale_profiles() {
    clear_stale_profiles_in(
        &profile_root(),
        std::process::id(),
        engine_processes::is_running,
    );
}

/// `clear_stale_profiles` over one root and liveness predicate (testable).
/// ORDER per entry: skip names `== own_pid` or starting `own_pid-` (this run's own folders:
/// `<pid>` and `<pid>-pin-<n>`); else parse the leading `-`-separated number as a run pid and
/// skip when `is_alive(pid)`; every other directory (including unparsable names) is removed.
/// Non-directories are never touched.
fn clear_stale_profiles_in(root: &Path, own_pid: u32, is_alive: impl Fn(u32) -> bool) {
    let ours = own_pid.to_string();

    let Ok(entries) = std::fs::read_dir(root) else {
        return;
    };

    for entry in entries.flatten() {
        // This run's own folders, whatever the suffix: `<pid>` is the hover engine's,
        // `<pid>-pin-<n>` is a pin viewer's (`a_pins_profile_folder`).
        let name = entry.file_name().to_string_lossy().to_string();

        if name == ours || name.starts_with(&format!("{ours}-")) {
            continue;
        }

        // Leading number before `-` is the run pid; a live process's folder is not this sweep's to
        // clear (includes a viewer process of this run, which has its own pid).
        if let Some(pid) = name
            .split('-')
            .next()
            .and_then(|prefix| prefix.parse::<u32>().ok())
        {
            if pid != own_pid && is_alive(pid) {
                continue;
            }
        }

        if entry.path().is_dir() {
            let _ = std::fs::remove_dir_all(entry.path());
        }
    }
}

/// Remove profile folders of process `pid` inside `profile_root()` and nowhere else: `<pid>` and
/// every `<pid>-pin*` (`remove_profile_for_pid_in`).
/// CONTRACT: a folder a browser still holds is locked on Windows; the removal error is ignored —
/// it is a cache the next start's `clear_stale_profiles` may take once the browser is gone.
/// Callers: `src/engines/webview_preview/pages.rs::shutdown` and
/// `src/engines/pdf_viewer.rs::shutdown` (after `engine_processes::end_our_browsers`), and
/// `src/app/viewer.rs::reap_the_dead_viewer` (after `reap_run` + `end_browsers_started_by_run`).
pub(crate) fn remove_profile_for_pid(pid: u32) {
    remove_profile_for_pid_in(&profile_root(), pid);
}

/// `remove_profile_for_pid` over one root; `pid == 0` is a no-op (removes nothing); removes only
/// directories named `<pid>` or starting `<pid>-pin` (not `1234-other`, not `12345`).
fn remove_profile_for_pid_in(root: &Path, pid: u32) {
    if pid == 0 {
        return;
    }

    let Ok(entries) = std::fs::read_dir(root) else {
        return;
    };

    let own = pid.to_string();
    let pin_prefix = format!("{pid}-pin");

    for entry in entries.flatten() {
        let name = entry.file_name().to_string_lossy().to_string();
        if name == own || name.starts_with(&pin_prefix) {
            let path = entry.path();
            if path.is_dir() {
                let _ = std::fs::remove_dir_all(path);
            }
        }
    }
}

/// Bound on one engine creation attempt (`Host::create` in
/// `src/engines/webview_preview/host.rs`): one deadline covers environment creation and all
/// controller retries (`create_environment_and_new_browsers`, `create_controller`).
/// UNIT: seconds (20). WHY one shared deadline: a silent runtime spends it once rather than
/// getting a fresh timeout per retry.
pub(super) const HOST_CREATION_TIMEOUT: Duration = Duration::from_secs(20);

pub(crate) use crate::engines::webview_host::{create_controller, file_url, remaining, wide};

/// Strip WebView2 browser UI and page-to-app channels from `webview`: default context menus,
/// DevTools, zoom control, status bar, web messages (`SetIsWebMessageEnabled(false)`), and
/// browser accelerator keys (`ICoreWebView2Settings3::SetAreBrowserAcceleratorKeysEnabled(false)`,
/// e.g. find bar/print dialog).
/// CONTRACT: script execution is the one document-dependent setting and is not set here; it is
/// set per navigation via `set_scripts`. Errors from each setter are ignored.
pub(super) fn configure(webview: &ICoreWebView2) {
    unsafe {
        if let Ok(settings) = webview.Settings() {
            let _ = settings.SetAreDefaultContextMenusEnabled(false);
            let _ = settings.SetAreDevToolsEnabled(false);
            let _ = settings.SetIsZoomControlEnabled(false);
            let _ = settings.SetIsStatusBarEnabled(false);
            let _ = settings.SetIsWebMessageEnabled(false);
        }

        if let Ok(settings3) = webview.Settings().and_then(|settings| {
            settings.cast::<webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2Settings3>()
        }) {
            let _ = settings3.SetAreBrowserAcceleratorKeysEnabled(false);
        }
    }
}

/// Enable or disable script execution in `webview` (`SetIsScriptEnabled`).
/// CONTRACT: must run before `Navigate`; `Host::navigate`
/// (`src/engines/webview_preview/host.rs`) sets `page_runs(path)` right before navigating because
/// the document is read as it loads.
/// WHY per document: it is the one browser setting that is a property of the document (running
/// HTML page vs looked-at SVG/font picture), not of the engine.
pub(super) fn set_scripts(webview: &ICoreWebView2, on: bool) {
    if let Ok(settings) = unsafe { webview.Settings() } {
        let _ = unsafe { settings.SetIsScriptEnabled(on) };
    }
}

/// `path`'s modification time as milliseconds since the Unix epoch, or `0` when metadata/mtime is
/// unreadable.
/// WHY: embedded in the page URL (`?v=<version>`; `pages.rs::write_page`, `frame_html`,
/// `html_page`) so an edited file is a different URL and the browser cache cannot answer with
/// the old document; `0` is cached like any other unchanged version.
/// UNIT: milliseconds since `UNIX_EPOCH`, `u64`; `0` sentinel for unreadable.
pub(super) fn file_version(path: &Path) -> u64 {
    std::fs::metadata(path)
        .and_then(|meta| meta.modified())
        .ok()
        .and_then(|modified| modified.duration_since(std::time::UNIX_EPOCH).ok())
        .map(|since| since.as_millis() as u64)
        .unwrap_or(0)
}

/// Map `TransparentBackground` to the controller's `COREWEBVIEW2_COLOR` (`SetDefaultBackgroundColor`
/// in `Host::show`, `src/engines/webview_preview/host.rs`).
/// UNIT: RGBA bytes; transparent `A=0`; black/white opaque; checkerboard `A=255, R=G=B=184` (184
/// is the average of the page's `#e0e0e0` / `#909090` squares), standing behind the page until
/// `src/engines/webview_preview/pages.rs::frame_page` paints the squares.
pub(super) fn background_color(background: TransparentBackground) -> COREWEBVIEW2_COLOR {
    match background {
        TransparentBackground::Transparent => COREWEBVIEW2_COLOR {
            A: 0,
            R: 0,
            G: 0,
            B: 0,
        },
        TransparentBackground::Black => COREWEBVIEW2_COLOR {
            A: 255,
            R: 0,
            G: 0,
            B: 0,
        },
        TransparentBackground::White => COREWEBVIEW2_COLOR {
            A: 255,
            R: 255,
            G: 255,
            B: 255,
        },
        // Checkerboard is the one backdrop the controller cannot be given (it takes one colour);
        // the page paints the squares (`pages.rs::frame_page`), so mid grey 184 stands behind
        // them until painted — average of `#e0e0e0` and `#909090`.
        TransparentBackground::Checkerboard => COREWEBVIEW2_COLOR {
            A: 255,
            R: 184,
            G: 184,
            B: 184,
        },
    }
}

#[cfg(test)]
mod profile_tests {
    use super::*;

    fn a_root(name: &str) -> PathBuf {
        let root = std::env::temp_dir()
            .join("rust-hover-preview-profile-tests")
            .join(name);
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).expect("a test root");
        root
    }

    /// Startup sweep (`clear_stale_profiles_in`): folders named for a live pid are kept, including
    /// live pids other than `own_pid` and their `-pin-*` folders; a dead pid's folder is removed.
    #[test]
    fn clear_stale_profiles_leaves_every_live_pid_alone() {
        let root = a_root("clear-stale");
        for name in ["4242", "4242-pin-0", "5151", "5151-pin-1", "6262"] {
            std::fs::create_dir_all(root.join(name)).expect("a profile folder");
        }

        let alive = |pid: u32| matches!(pid, 4242 | 5151 | 9999);
        clear_stale_profiles_in(&root, 9999, alive);

        assert!(root.join("4242").is_dir(), "a live hover profile is kept");
        assert!(root.join("4242-pin-0").is_dir(), "and its pin profiles too");
        assert!(root.join("5151").is_dir(), "another live pid is kept");
        assert!(root.join("5151-pin-1").is_dir());
        assert!(!root.join("6262").exists(), "a dead run's folder goes");

        let _ = std::fs::remove_dir_all(&root);
    }

    /// `remove_profile_for_pid_in` removes only `<pid>` and `<pid>-pin*` under the root: another
    /// suffix (`1234-other`), a longer pid (`12345`), other pids, and `pid == 0` are untouched.
    #[test]
    fn remove_profile_for_pid_is_scoped_to_that_pid_and_its_pin_profiles() {
        let root = a_root("remove-for-pid");
        for name in [
            "1234",
            "1234-pin-0",
            "1234-pin-1",
            "1234-other",
            "12345",
            "5678",
            "5678-pin-0",
        ] {
            std::fs::create_dir_all(root.join(name)).expect("a profile folder");
        }

        remove_profile_for_pid_in(&root, 1234);

        assert!(!root.join("1234").exists());
        assert!(!root.join("1234-pin-0").exists());
        assert!(!root.join("1234-pin-1").exists());
        assert!(
            root.join("1234-other").is_dir(),
            "a different suffix is not this pid's"
        );
        assert!(root.join("12345").is_dir(), "a longer pid is not this pid");
        assert!(
            root.join("5678").is_dir(),
            "another pid's profile is untouched"
        );
        assert!(root.join("5678-pin-0").is_dir());
        remove_profile_for_pid_in(&root, 0);
        assert!(
            root.join("5678").is_dir(),
            "zero names no process and removes nothing"
        );

        let _ = std::fs::remove_dir_all(&root);
    }
}
