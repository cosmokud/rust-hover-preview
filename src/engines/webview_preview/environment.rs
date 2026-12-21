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

/// The window the engine draws into: a popup of its own, topmost, tool-windowed and
/// refusing activation to begin with. The refusal is put on here rather than answered here
/// alone because it is the style that makes a click refuse as well, and it comes off for the
/// one document that runs (see `ex_style_for`).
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

/// A preview never takes the keyboard by itself: the pointer may be over it, but what is
/// being worked in is Explorer — unless the thing on screen is a page that runs, which is
/// the one document whose whole reading is a script answering keys, and a page that is
/// never activated is a page nothing can be typed into (see `mouse_activate_answers`).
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

/// What a click into the engine's window is answered with, given what the window is showing.
///
/// Two answers, because a preview is two things. A document and a specimen are looked at, and
/// the pointer being over one of them says nothing about the user having left the window they
/// are working in, so a click is refused activation and the caret stays where it was. A page
/// of HTML that runs is interacted with, and a click that refused to activate it would leave
/// a page on screen that no key could reach, which is a page the user is looking at a picture
/// of. So the one document that is a program rather than a picture takes the keyboard, and it
/// takes it only on a click — showing it is still `SW_SHOWNOACTIVATE`, so a hover never
/// steals the caret from what the hand is on.
pub(super) fn mouse_activate_answers(runs: bool) -> LRESULT {
    const MA_ACTIVATE: LRESULT = LRESULT(1);
    const MA_NOACTIVATE: LRESULT = LRESULT(3);

    if runs {
        MA_ACTIVATE
    } else {
        MA_NOACTIVATE
    }
}

/// The window's extended style as it is for a document that runs, or for one that is only
/// looked at: `WS_EX_NOACTIVATE` off for the first and on for the second.
///
/// The style is the standing part of the refusal — a window that carries it cannot be
/// activated by anything, the click included, which is why it has to come off before
/// `WM_MOUSEACTIVATE` can answer `MA_ACTIVATE` for a page that runs. Nothing else in the
/// style is touched: the window stays a tool window so it is nothing in the taskbar or on
/// the alt-tab, and stays topmost, since it is a preview the pointer is on top of. A style
/// that has come off for a page is put back for the next document, which is not one — so the
/// refusal is the default and the allowance is the exception made and taken away again.
///
/// **`source` is the pin's picture in a window that is nobody's window of the desktop's**, and
/// it is the film road's own pair instead (see `pin_film_thumbnail::source_ex_style`):
/// `WS_EX_LAYERED` at one part in 255 is a window that keeps drawing — and so keeps being a
/// thumbnail — while nothing of it reaches the screen, and `WS_EX_TRANSPARENT` is a press
/// falling through it to the pin whose band it fills. It is never a page that runs: that one
/// is clicked into, and a click into a window no hand can reach is a page nobody can use.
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

/// The alpha a source is composited at, one part in 255: a window the Shell draws the pin's picture from
/// while nothing of it reaches the screen itself (see `ex_style_for`, and
/// `pin_film_thumbnail::INVISIBLE_ALPHA`, which is the same number for the same reason).
pub(super) const SOURCE_ALPHA: u8 = 1;

/// The folder the engine keeps its own state in — under the local profile, because a
/// browser profile is not something to synchronize between machines.
///
/// One folder is one browser at a time, and that is the whole reason this is a folder
/// *per run* rather than one folder for the app. An environment pointed at a folder
/// another browser is already holding is answered with `ERROR_INVALID_STATE` when it
/// asks for its controller, and the browser that holds it may be one left behind by a
/// run that ended badly — a zombie whose app is gone and which holds the folder for as
/// long as it lives, which can be indefinitely. A run that keeps its state in a folder
/// of its own cannot be blocked by any of that: the worst a leftover can do is take up
/// space, and the next start clears it away.
///
/// `RHP_WEBVIEW_PROFILE` names a folder for one run of the probes, so that a probe can
/// run beside a running app without either of them noticing the other.
pub(super) fn user_data_folder() -> PathBuf {
    if let Some(folder) = std::env::var_os("RHP_WEBVIEW_PROFILE") {
        return PathBuf::from(folder);
    }

    profile_root().join(std::process::id().to_string())
}

/// The runs that left a profile folder behind.
///
/// Every folder under the browser's profile root is named for the run that made it,
/// so a folder that is not this run's names a run whose browser may still be holding
/// it — which is what reaches a browser left by a version of this app that wrote no
/// record of it. Read at startup, before this run has a folder of its own.
pub(crate) fn stale_profile_pids() -> Vec<u32> {
    engine_processes::stale_run_pids(&profile_root())
}

/// The folder a *pin's* PDF viewer keeps its state in: a folder of its own under the run's own
/// root, because one folder is one browser at a time and the hover engine already holds the run's
/// (see `user_data_folder`). It is named for the run it belongs to, so the sweep that ends a crashed
/// run's browsers and clears its folders reaches it by the same road (`app::engine_processes::stale_run_pids`,
/// `clear_stale_profiles`).
pub(crate) fn a_pins_profile_folder(instance: u32) -> PathBuf {
    profile_root().join(format!("{}-pin-{instance}", std::process::id()))
}

/// The folder the per-run folders live in.
///
/// A test build keeps its runs' folders in one of the tests' own, never the machine's:
/// the root a run of the app somebody is actually running holds its profiles in, which
/// its next start clears and this one must not write into.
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

/// Where a test build keeps its profiles while a test does not name a folder of its
/// own: one folder of the tests' own, never the machine's.
#[cfg(test)]
fn test_folder() -> PathBuf {
    std::env::temp_dir()
        .join(format!("rust-hover-preview-tests-{}", std::process::id()))
        .join("webview")
}

/// Clear away the folders earlier runs left, which nothing is using any more.
///
/// **A folder whose run is still alive is left alone, whatever its pid is.** A viewer process of
/// this same run — the one that has just started beside this tray — keeps its profile under its
/// own pid, and a sweep that skipped only the tray's own pid would delete a live viewer's browser
/// state out from under it. A folder a browser is still holding is left where it is as well: it
/// cannot be removed while it is open. What is left is taken by the next start, once whatever
/// held it is gone. Called once, before anything can create a folder of this run's own.
pub(crate) fn clear_stale_profiles() {
    clear_stale_profiles_in(
        &profile_root(),
        std::process::id(),
        engine_processes::is_running,
    );
}

/// The sweep above over one root and one answer for whether a pid is alive.
fn clear_stale_profiles_in(root: &Path, own_pid: u32, is_alive: impl Fn(u32) -> bool) {
    let ours = own_pid.to_string();

    let Ok(entries) = std::fs::read_dir(root) else {
        return;
    };

    for entry in entries.flatten() {
        // This run's own folders are its own however they are suffixed: `1234` is the hover engine's
        // and `1234-pin-0` is a pin's viewer's (see `a_pins_profile_folder`).
        let name = entry.file_name().to_string_lossy().to_string();

        if name == ours || name.starts_with(&format!("{ours}-")) {
            continue;
        }

        // Folder names begin with the run that made them; a run whose process is still alive is
        // not this sweep's to clear.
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

/// Remove the profile folders of the process `pid` — `<pid>` and every `<pid>-pin*` — inside the
/// profiles root and nowhere else.
///
/// A browser that is still holding a folder keeps it locked, and that failure is ignored: the
/// folder is a cache that the next start's `clear_stale_profiles` may take once the browser is
/// gone. Called after `end_our_browsers` at shutdown and after a dead viewer is reaped.
pub(crate) fn remove_profile_for_pid(pid: u32) {
    remove_profile_for_pid_in(&profile_root(), pid);
}

/// The removal above over one root.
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

/// How long the engine may take to be had at all — the environment and the controller
/// together — before the attempt is read as one that will not answer.
pub(super) const HOST_CREATION_TIMEOUT: Duration = Duration::from_secs(20);

pub(crate) use crate::engines::webview_host::{create_controller, file_url, remaining, wide};

/// The browser's own furniture, all of it taken away: the context menu, the tools, the zoom,
/// the status bar, the web messages a page could reach this app's threads through, and the
/// accelerator keys a browser answers for itself — a find bar, a print dialog — which belong
/// to no preview.
///
/// None of these says anything about the document. Whether it runs is not decided here, and
/// that is the one setting of the browser's that is not the same for every document this
/// engine is given (see `set_scripts`).
pub(super) fn configure(webview: &ICoreWebView2) {
    unsafe {
        if let Ok(settings) = webview.Settings() {
            let _ = settings.SetAreDefaultContextMenusEnabled(false);
            let _ = settings.SetAreDevToolsEnabled(false);
            let _ = settings.SetIsZoomControlEnabled(false);
            let _ = settings.SetIsStatusBarEnabled(false);
            let _ = settings.SetIsWebMessageEnabled(false);
        }

        // The keys a browser answers for itself — a find bar, a print dialog — belong
        // to no preview.
        if let Ok(settings3) = webview.Settings().and_then(|settings| {
            settings.cast::<webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2Settings3>()
        }) {
            let _ = settings3.SetAreBrowserAcceleratorKeysEnabled(false);
        }
    }
}

/// Whether the engine is to run the code in the document it is pointed at: the one setting of
/// the browser's that is a property of the document in it rather than of the engine, and so is
/// made as the document is pointed at (see `Host::navigate`).
pub(super) fn set_scripts(webview: &ICoreWebView2, on: bool) {
    if let Ok(settings) = unsafe { webview.Settings() } {
        let _ = unsafe { settings.SetIsScriptEnabled(on) };
    }
}

/// A file's version: when it was last written, in milliseconds since the epoch, and
/// nothing at all when that cannot be read.
///
/// It goes into the URL the document is drawn by, so an edited file is a different URL
/// and the browser's cache cannot answer a hover with the document as it was. A version
/// that cannot be read is a URL a hover shares with the previous one, which is no worse
/// than not asking: what comes back is the cache's copy of a document that has not been
/// changed as far as this app can tell.
pub(super) fn file_version(path: &Path) -> u64 {
    std::fs::metadata(path)
        .and_then(|meta| meta.modified())
        .ok()
        .and_then(|modified| modified.duration_since(std::time::UNIX_EPOCH).ok())
        .map(|since| since.as_millis() as u64)
        .unwrap_or(0)
}

/// The engine's background, which is what the preview's own backdrop setting means to a
/// window that composites for itself.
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
        // A checkerboard is the one backdrop the engine cannot be given: it is drawn by
        // whatever composites the frame, and this window composites its own. The page
        // paints it instead — see `frame_page` — so what this colour is is what stands
        // behind the page until it has been drawn: mid grey, which is what the squares
        // average to.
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

    /// A folder whose run is still alive is never removed by a startup sweep, whoever that run
    /// is; a folder whose run is gone is.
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

    /// Removing one pid's profiles touches only `<pid>` and `<pid>-pin*` inside the root.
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
