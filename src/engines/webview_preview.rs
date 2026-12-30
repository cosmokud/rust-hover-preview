//! WebView2-backed preview engine for SVG documents, font specimens, and HTML pages when
//! `render_html` is on.
//!
//! No SVG, font, or HTML page is rasterized by this app: the engine draws them with the WebView2
//! runtime Windows 11 ships (Chromium), the only complete SVG implementation available without
//! installing anything. A machine without the runtime has `is_available`/`can_draw` false and no
//! SVG/font/HTML preview (`api::draws`).
//!
//! Fonts: all five formats (`otf,ttc,ttf,woff,woff2`) are containers around outlines the browser
//! reads directly. The page is a specimen built from `src/readers/font_preview.rs` tables (font
//! name + character-map sample lines, `font_preview::probe_face`). A collection (`.ttc`) cannot
//! have a face named from a page, so the face selected by `config.ttc_face` is extracted to a
//! standalone font by `font_preview::browser_source`, and that file is what the page loads.
//!
//! Layout loop vs engine: the preview loop measures the document and publishes a want with the
//! layout's screen box (`pages::show`, `pages::wanted_here`, `pages::place`); the engine thread
//! owns a separate top-level `WS_POPUP` host window and navigates it. The window is separate
//! because the preview surface is a layered (`WS_EX_LAYERED`) window that cannot host a browser
//! child — same shape as hosted video players.
//!
//! TTL: one engine and thread are kept warm between documents. The browser (`Host`) is let go after
//! `AppConfig::webview_idle` (tray `WebView2 TTL`; default `EngineIdle::Away` = run away or browser
//! idle reaching `afk_timer_seconds`; `Seconds(n)`; `Indefinite`), never while the window is
//! showing (`engine.rs::engine_thread`). Cold start creates the WebView2 environment/controller
//! (hover shows its waiting spinner); a warm navigate costs milliseconds. Idle expiry drops only
//! the `Host`/browser: the engine thread stays parked on its command channel for the run and starts
//! a new host for the next document (a thread that exited with its browser would leave no drawer
//! for the rest of the run). `pages::release` (resume from sleep) and `pages::shutdown` end the
//! thread too.
//!
//! Rules the browser runs under: `api::BROWSER_ARGUMENTS` includes
//! `--host-resolver-rules="MAP * ~NOTFOUND"` (nothing remote is fetched), `--hide-scrollbars`, and
//! a 32 MiB disk-cache cap. SVG (`pages::frame_page`) and font specimen (`pages::font_page`) pages
//! are non-scripted (`environment::set_scripts(..., page_runs(path))` is false for both). HTML is
//! the one deliberate exception: with `render_html` on (`api::page_runs`), `pages::html_page`
//! frames the file in `<iframe sandbox="allow-same-origin allow-scripts">` and scripts run (no top
//! navigation, popups, or forms), because a self-drawing page is a blank frame without a run.
//!
//! Between documents the browser is kept but suspended: `host::Host::hide` hides the window then
//! calls `Host::suspend` (`TrySuspend` + low memory target); `host::Host::wake` restores the memory
//! target and resumes. `api::page_runs` / `api::the_shown_page_runs` decide whether the on-screen
//! page is interactive (a running page holds its band; SVG and fonts never do).

mod api;
mod engine;
mod environment;
mod host;
mod pages;

pub(crate) use api::{
    browser_pid, can_draw, draws, is_available, is_behind, is_showing, page_runs, screen_rect,
    showing_hwnd, showing_path, take_failure_notice, the_shown_page_runs, Area,
};
pub(crate) use engine::trace;
pub(crate) use environment::{
    a_pins_profile_folder, clear_stale_profiles, remove_profile_for_pid, stale_profile_pids,
};
pub(crate) use pages::{
    hide, hide_html_preview, place, raise, release, show, shutdown, wake, wanted_here,
};

// Test-only access to internals, for the tests in this module and the pinned-preview tests under
// `src/ui/preview_window/tests/`; five submodules: api, engine, environment, host, pages.
#[cfg(test)]
pub(crate) use api::stand_the_shown_document_in;
#[cfg(test)]
pub(crate) use api::stand_the_shown_page_in;
#[cfg(test)]
use api::{drop_placement, take_placement, ENGINE, PLACED, PLACE_ASKED};
#[cfg(test)]
use api::{last_timings, page_runs_under, runtime_version};
#[cfg(test)]
use environment::{ex_style_for, file_url, mouse_activate_answers};
#[cfg(test)]
use pages::{
    ask_place, box_change, escape_attribute, font_page, frame_html, frame_page, html_page,
    specimen_html, BoxChange,
};
#[cfg(test)]
pub(crate) use pages::{clear_want_for_test, publish_want_for_test};

/// Current page placement (`PLACED`) without taking it: the (path, area) a pin asked the engine to
/// move its page to. Used by pinned-preview tests (`src/ui/preview_window/tests/pin_bubble_space.rs`)
/// to check a placement road asked for a box.
#[cfg(test)]
pub(crate) fn placed_for_test() -> Option<(PathBuf, Area)> {
    PLACED
        .lock()
        .ok()
        .and_then(|placed| placed.as_ref().map(|p| (p.path.clone(), p.area)))
}

/// Clear `PLACED`/`PLACE_ASKED` (`drop_placement`) so a test can tell its own placement ask from one
/// left by an earlier road.
#[cfg(test)]
pub(crate) fn clear_placement_for_test() {
    drop_placement();
}

#[cfg(test)]
use crate::config::config::TransparentBackground;
#[cfg(test)]
use std::path::{Path, PathBuf};
#[cfg(test)]
use std::sync::atomic::Ordering;
#[cfg(test)]
use std::time::{Duration, Instant};
#[cfg(test)]
use windows::Win32::Foundation::LRESULT;
#[cfg(test)]
use windows::Win32::UI::WindowsAndMessaging::{WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST};

#[cfg(test)]
mod tests;
