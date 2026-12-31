//! Hover film host: top-level window of this app's holding a hovered film's picture so a pin can
//! promote the same host (and player) without a second launch.
//!
//! WHY not the player's own window: it belongs to another process, so it cannot be restyled/owned
//! into this app's pin host; both engines make their own window (mpv is launched with no `--wid`,
//! FFmpeg's player has no embed switch), and the hover needs a Shell thumbnail destination anyway
//! (`pin_film_thumbnail`).
//!
//! WHY top-level, off-screen, hidden: until the Shell composes a picture the host draws black; it
//! is created off every display, placed at the hover's box, shown only when `the_hover_picture_is_ready`.
//!
//! WHY disabled, never activated: a press on the picture is the hover's press and `WindowFromPoint`
//! skips a disabled window. The pin's host keeps presses via `WM_NCHITTEST` `HTTRANSPARENT`
//! (`pin_film_host::answer_a_host`) because a disabled window can neither be activated nor put down
//! and the pair's taskbar button is worn by the pin's host. `WS_EX_NOACTIVATE` keeps a hover from
//! taking focus off a file being renamed.
//!
//! Take-up: a pin promotes this window into its own host
//! (`pin_film_host::promote_the_hover_film_host`), so the hover's source registration is already in
//! the window that becomes the pin's and the take-up asks neither player nor source for anything.
//!
//! Ownership: the host belongs to the hover, not the player — a replacing hover reuses it while the
//! old player is still in it; every film-hover end takes it down (`video_playback::kill_player_process`,
//! `requests::hide_preview`, the loop's `Hide` -> `pin_lifecycle::take_the_hover_down`). A host a pin
//! took up belongs to the pin (`pin_film_host`).
//!
//! GOTCHA — a model's host outlives its hover (`Engine → F3D TTL`, `config.f3d_idle`): f3d is launched
//! with the file it draws and cannot open another, so a kept viewer only ever serves the same model
//! again, saving the 200–400 ms a cold viewer takes. Hover end hides the host, keeps the player and
//! registration; the next hover of that file re-shows the same host (`keep_a_model_warm`,
//! `the_warm_model_is_back`). A kept viewer is let go by `tick_the_warm_model` (TTL or exited
//! player), `release_the_warm_model` (sleep resume), `note_hover_film_host_player` (another player
//! takes the host) or `take_down_the_hover_film_host` (direct teardown on the host's thread). Films
//! keep their road: mpv's resident keeps the player, and the next film gets a new host.

use std::sync::atomic::{AtomicIsize, AtomicU32, Ordering};
use std::sync::Once;

use windows::core::w;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::Graphics::Gdi::{GetStockObject, HBRUSH, NULL_BRUSH};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Input::KeyboardAndMouse::EnableWindow;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassExW, ShowWindow, ShowWindowAsync,
    SW_HIDE, SW_SHOWNOACTIVATE, WNDCLASSEXW, WS_CLIPCHILDREN, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW,
    WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_POPUP,
};

use super::pin_trace::note_pin_trace;
use super::*;
use crate::config::config::EngineIdle;

/// Window class of the hover film host. Separate from the pin host's class: the two hosts are
/// created with different styles/ex-styles — this one a disabled, no-activate, topmost,
/// press-transparent `WS_EX_TOOLWINDOW` with no icon (`hover_film_host::create`); the pin host an
/// ordinary `WS_EX_APPWINDOW` popup carrying the app icon and the pair's taskbar button
/// (`pin_film_host::create_raw_host`) — while both window procedures route through
/// `pin_film_host::answer_a_host` (see `the_default_answer`).
const HOVER_FILM_HOST_CLASS: windows::core::PCWSTR = w!("RustHoverPreviewHoverFilmHost");

unsafe extern "system" fn the_default_answer(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // This window can become a pin's host, so it answers everything a pin's host does: a pin taken up
    // on a hover's running film keeps this window rather than making another
    // (`pin_film_host::promote_the_hover_film_host`). The band erase, the cover a relaunch left
    // standing, the Shell's close, taskbar minimize/restore and the button's still all come from
    // `pin_film_host::answer_a_host`.
    if let Some(answer) = unsafe { pin_film_host::answer_a_host(hwnd, msg, wparam, lparam) } {
        return answer;
    }

    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// HWND of the hover film host (`0` = none).
static HOVER_FILM_HOST: AtomicIsize = AtomicIsize::new(0);
/// Pid of the player this app has begun into the hover's host (`0` = none).
static HOVER_FILM_HOST_PLAYER: AtomicU32 = AtomicU32::new(0);
/// File the host's player was begun for; lets `the_hover_film_to_adopt` prove the host's player is
/// the film a pin was given rather than another hover's.
static HOVER_FILM_HOST_PATH: Lazy<Mutex<Option<PathBuf>>> = Lazy::new(|| Mutex::new(None));
/// Thread that created the host; Windows only lets that thread destroy it.
static HOVER_FILM_HOST_THREAD: AtomicU32 = AtomicU32::new(0);
static HOVER_FILM_HOST_CLASS_REGISTERED: Once = Once::new();

/// The host the hovered film is drawn in, or nothing while there is none.
pub(super) fn hover_film_host() -> Option<HWND> {
    let host = HOVER_FILM_HOST.load(Ordering::SeqCst);
    (host != 0).then_some(HWND(host as *mut _))
}

/// The player this app has begun into the hover's host.
pub(super) fn hover_film_host_player() -> Option<u32> {
    let player = HOVER_FILM_HOST_PLAYER.load(Ordering::SeqCst);
    (player != 0).then_some(player)
}

/// File the hover host's player was begun for, or `None` when `pid` is not the host's player or no
/// path is recorded (see `pin_film_thumbnail::the_film_the_player_plays`).
pub(super) fn the_hover_players_file(pid: u32) -> Option<PathBuf> {
    if hover_film_host_player() != Some(pid) {
        return None;
    }
    HOVER_FILM_HOST_PATH
        .lock()
        .ok()
        .and_then(|held| held.clone())
}

/// Record `pid` as the player begun into the hover's host for `path`, before its source window is
/// adopted (adoption and take-up target this pid, not an older film's).
///
/// ORDER: a warm model held by the host is taken out and killed when a *different* player takes the
/// host — the window and its registration are reused, and the kept process is a picture of another
/// file (`keep_a_model_warm`). The new pid/path are recorded before the old player is ended.
pub(super) fn note_hover_film_host_player(pid: u32, path: &Path) {
    let taken_over = {
        let Ok(mut held) = WARM_MODEL.lock() else {
            return;
        };
        match held.as_ref().map(|warm| warm.pid) {
            Some(warm) if warm != pid => held.take(),
            _ => None,
        }
    };
    // ORDER: name the new player before ending the old one, so the kill's bookkeeping
    // (`clear_video_process_state` -> `take_down_the_hover_film_host_if_it_held`) finds a host that
    // is no longer the warm player's and leaves it standing — destroying it here would be a black
    // rectangle with no registration in it.
    HOVER_FILM_HOST_PLAYER.store(pid, Ordering::SeqCst);
    if let Ok(mut held) = HOVER_FILM_HOST_PATH.lock() {
        *held = Some(path.to_path_buf());
    }
    if let Some(mut warm) = taken_over {
        note_pin_trace!(
            "warm model let go pid {}: another player takes the host",
            warm.pid
        );
        let _ = warm.player.kill();
        engine_processes::forget(warm.pid);
        ffplay_window::clear_video_process_state(warm.pid);
    }
}

/// The hover's host for a pin to promote, when the media on screen is hostable (a film on the
/// mpv/ffplay route, or a model with `f3d_render::available()`), `VIDEO_PID` is the host's player for
/// `path`, and that player's source window is the live adopted one (`the_hover_player_is_drawing`).
/// `None` when the hover has no live source in the host to move.
pub(super) fn the_hover_film_to_adopt(path: &Path) -> Option<HWND> {
    // Media-type gate: the media on screen decides (the launch gate is `the_hover_film_is_kept_in_a_host`).
    // A video on the mpv/ffplay route, or a model with f3d available; a sound, the media engine and an
    // unhosted picture are not hostable.
    let hostable = match current_media_type() {
        Some(MediaType::Video) => matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay),
        Some(MediaType::Model) => f3d_render::available(),
        _ => false,
    };
    if !hostable {
        return None;
    }

    // The source registration belongs to this host: a take-up promotes the window with the
    // registration already in it (see `pin_film_thumbnail` and
    // `pin_film_host::promote_the_hover_film_host`). A source not adopted yet has no picture to move.
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if !the_hover_player_was_begun_in_the_host(pid) || !the_hover_player_is_drawing(pid) {
        return None;
    }

    let matches = HOVER_FILM_HOST_PATH
        .lock()
        .ok()
        .and_then(|held| held.as_deref().map(|held| held == path))
        .unwrap_or(false);
    matches.then(hover_film_host).flatten()
}

/// Forget the hover's host after handing its window to the pin: the window is the pin's from here,
/// so the hover's own take-down must not destroy it (`pin_film_host::promote_the_hover_film_host`).
pub(super) fn forget_the_hover_film_host_that_was_handed_over(host: HWND) {
    if hover_film_host() != Some(host) {
        return;
    }
    // A warm model a pin took up goes with the window, now the pin's: drop only the hover's record —
    // never kill the process or unregister the thumbnail (`pin_film_host::promote_the_hover_film_host`).
    if let Ok(mut held) = WARM_MODEL.lock() {
        *held = None;
    }
    HOVER_FILM_HOST.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_THREAD.store(0, Ordering::SeqCst);
    if let Ok(mut held) = HOVER_FILM_HOST_PATH.lock() {
        *held = None;
    }
}

/// Whether a hovered `path` is kept in a hover host: a film on the mpv/ffplay route, or a model when
/// f3d is available, while Pin Mode is on and no pin is up. A hosted film is drawn through the
/// Shell's thumbnail of the player's own window, so a pin's take-up can promote the running host (and
/// player) without beginning a second one; the media engine, a sound and an unhosted picture keep
/// their own windows.
///
/// Asked by both launch roads: `video_playback::start_video_playback_where` /
/// `start_mpv_video_playback` (mpv/ffplay) and `f3d_player::launch` (models). The audio road never
/// asks it (`audio_engine::start_audio_player` begins its player directly). Take-up has its own gate,
/// on the media on screen (`the_hover_film_to_adopt`).
pub(super) fn the_hover_film_is_kept_in_a_host(path: &Path) -> bool {
    !pinned()
        && pin_enabled()
        && (matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay)
            || (f3d_render::available() && named_as(path, PreviewType::Models)))
}

/// Whether the hover host exists and `pid` is the player recorded in it (`pid == 0` is never it).
pub(super) fn the_hover_player_was_begun_in_the_host(pid: u32) -> bool {
    pid != 0 && hover_film_host().is_some() && hover_film_host_player() == Some(pid)
}

/// Whether `pid`'s own window is the source adopted into the hover's host and still live
/// (`pin_film_thumbnail::the_source_is_up`), whichever engine made it — the precondition a hover's
/// start waits on. Does not say the Shell has composed a picture yet (see
/// `the_hover_picture_is_ready`).
pub(super) fn the_hover_player_is_drawing(pid: u32) -> bool {
    hover_film_host().is_some()
        && the_hover_player_was_begun_in_the_host(pid)
        && pin_film_thumbnail::the_source_is_up(pid)
}

/// Reuse the hover host when its handle is still a live window, else create it; place it at `rect`
/// and leave it off screen until a picture is composed in it (`the_hover_picture_is_ready`). This is
/// the DWM-thumbnail destination for whichever engine made the source, and the window a pin's host is
/// promoted from (`pin_film_host::promote_the_hover_film_host`).
pub(super) unsafe fn take_up_the_hover_film_host(rect: ScreenRegion) -> Option<HWND> {
    // A stale handle is not the host: a window dies with the thread that created it, and
    // `take_down_the_hover_film_host` forgets the same dead handle for the same reason.
    let host = match hover_film_host().filter(|host| unsafe { IsWindow(*host) }.as_bool()) {
        Some(host) => host,
        None => unsafe { create()? },
    };
    unsafe { place_the_hover_film_host(rect) };
    Some(host)
}

/// Move the host to `rect` (clamped to at least 1x1) without showing it, and re-point the Shell's
/// thumbnail crop at the new box: a hover move, relayout or re-show lands here.
pub(super) unsafe fn place_the_hover_film_host(rect: ScreenRegion) {
    let Some(host) = hover_film_host() else {
        return;
    };

    let width = (rect.2 - rect.0).max(1);
    let height = (rect.3 - rect.1).max(1);
    let _ = SetWindowPos(
        host,
        HWND::default(),
        rect.0,
        rect.1,
        width,
        height,
        SWP_NOZORDER | SWP_NOACTIVATE,
    );
    // A composed picture follows its host's box: `the_band_was_placed` -> `settle_the_registration`
    // re-asks the thumbnail crop and may do a bounded synchronous `mpv_ipc::get_property(pid,
    // "osd-dimensions")` read (`the_pictures_area`) when the client changed or a cached answer is
    // behind it, and post `move_the_source` (`SWP_NOSIZE | SWP_ASYNCWINDOWPOS`) to keep the crop
    // on screen; the source is never resized. A host with no picture has nothing to re-point.
    pin_film_thumbnail::the_band_was_placed(host);
}

/// Show the hover host without activating (`SW_SHOWNOACTIVATE`); hiding has its own roads
/// (`hide_the_hover_film_host`, `take_down_the_hover_film_host`).
pub(super) unsafe fn set_the_hover_film_host_visible(visible: bool) {
    if let Some(host) = hover_film_host() {
        let _ = ShowWindow(host, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE });
    }
}

/// UNIT: the loop keeps a video's box as `(x, y, width, height)`; every window placement
/// (`ScreenRegion`) takes `(left, top, right, bottom)`.
pub(super) fn the_hover_box_as_a_region(box_: (i32, i32, i32, i32)) -> ScreenRegion {
    let (x, y, width, height) = box_;
    (x, y, x + width, y + height)
}

/// Whether `pid`'s source is adopted into the hover's host and the Shell has composed a picture in
/// it — the gate a hosted hover's start waits on, and the gate `the_warm_model_is_back` re-shows on.
///
/// GOTCHA: films and models share this gate; for a model the source's "drew" latch is the viewer's
/// own loading report (`pin_film_thumbnail::the_source_drew`, latched on the adoption's record), so a
/// kept warm model answers `true` with no wait for as long as its record stands (`keep_a_model_warm`).
pub(super) fn the_hover_picture_is_ready(pid: u32) -> bool {
    let Some(host) = hover_film_host() else {
        return false;
    };
    the_hover_player_is_drawing(pid) && pin_film_thumbnail::the_picture_is_composed_in(host, pid)
}

/// A model kept warm: its file, pid, process handle, and the clock `Engine → F3D TTL` runs on.
///
/// `WARM_MODEL` is keyed by `path` because the hover's own record is gone once it hides:
/// `pin_lifecycle::take_the_hover_down` clears `current_video_path`, while `VIDEO_PID` still holds
/// the warm pid until the model is let go and `ffplay_window::clear_video_process_state` runs. A
/// re-show finds the viewer by the one fact still true of both hovers: the file.
///
/// The process handle lives here rather than in the hover's dropped media: a kept engine is no
/// longer on screen or the hover's, yet is still this app's to end, and the handle ends that pid
/// without an image-name check.
struct WarmModel {
    path: PathBuf,
    pid: u32,
    player: video_playback::PlayerProcess,
    /// When it last went off screen (its TTL start), or `None` while it is the hover's picture on
    /// screen: an on-screen model is never let go by the clock.
    idle_since: Option<Instant>,
}

static WARM_MODEL: Mutex<Option<WarmModel>> = Mutex::new(None);

/// `Engine → F3D TTL` as it stands (`CONFIG.f3d_idle`, an `EngineIdle`); `EngineIdle::Away` if the
/// config lock is poisoned.
fn the_ttl() -> EngineIdle {
    CONFIG
        .lock()
        .map(|config| config.f3d_idle)
        .unwrap_or(EngineIdle::Away)
}

/// Whether a model off screen for `idle_for` may be let go: the shared `EngineIdle` rule
/// ([`crate::app::afk::engine_is_idle`]). `Away` expires on the run's away clock or when `idle_for`
/// reaches `afk_timer_seconds`; `Seconds(n)` at `idle_for >= n` (`Seconds(0)`, the tray's
/// `Never (0 seconds)`, lets it go at once); `Indefinite` never.
pub(super) fn the_warm_model_may_be_let_go(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
}

/// Whether a model is held warm. Asked before destroying the host
/// (`pin_lifecycle::take_the_hover_down`, `video_playback::stop_video_playback`), because the host
/// *is* the kept picture (`keep_a_model_warm`).
pub(super) fn a_model_is_kept_warm() -> bool {
    WARM_MODEL.lock().ok().is_some_and(|held| held.is_some())
}

/// Whether `pid` is the model kept warm: `ffplay_window::kill_stray_video_process` skips it (a kept
/// engine is not a stray), and `video_playback::ensure_video_window_topmost` skips re-showing its
/// host (`keep_a_model_warm`).
pub(super) fn the_warm_model_is(pid: u32) -> bool {
    pid != 0
        && WARM_MODEL
            .lock()
            .ok()
            .and_then(|held| held.as_ref().map(|warm| warm.pid))
            == Some(pid)
}

/// Whether `path` is the file of the model kept warm — what makes a repeat hover of it no launch at
/// all: the hover's hide cleared `current_video_path`, so the re-show asks this rather than a pid
/// record that is gone (see `should_start_a_hover_player`, `the_warm_model_is_back`).
pub(super) fn the_warm_model_holds(path: &Path) -> bool {
    WARM_MODEL
        .lock()
        .ok()
        .and_then(|held| held.as_ref().map(|warm| warm.path == path))
        .unwrap_or(false)
}

/// Whether this hover needs a player begun: no player on record for `path` (`current != Some(path)`)
/// or its process not running.
///
/// GOTCHA: a file a kept model holds needs none, whatever the hover's own record says.
/// `pin_lifecycle::take_the_hover_down` clears `current_video_path` when the hover ends, so asking by
/// the pid alone yielded a second cold f3d for a file already drawn behind the hide — two launches
/// and two host shows for one hover, measured (`keep_a_model_warm`).
pub(super) fn should_start_a_hover_player(
    path: &Path,
    current: Option<&Path>,
    process_running: bool,
) -> bool {
    // Asked before the hover facts are read so `WARM_MODEL`'s lock is taken alone, with no other
    // lock (`CONFIG`) held across it.
    let warm = the_warm_model_holds(path);
    !warm && (current != Some(path) || !process_running)
}

/// Keep a model's f3d warm rather than ending it: what makes a repeat hover of a model instant
/// instead of another cold launch (200–400 ms for a cold viewer plus a host made again).
///
/// WHY: a hover ending ends its player (`video_playback::kill_player_process`), right for a film
/// whose playback is over; a model is a still scene, so the same f3d can show the same file again for
/// free.
///
/// CONTRACT: `true` only for `kind == Some(MediaType::Model)`, not `pinned()`, the hover's player
/// being the host's player for a recorded file, and the picture composed (`the_hover_picture_is_ready`).
/// On `true` the process has been taken out of `player`, the host hidden, and the model recorded in
/// `WARM_MODEL`. Films are not kept (mpv's resident keeps the player; the media engine has no
/// process); a hosted player a pin took up is the pin's and its host is no longer the hover's
/// (`forget_the_hover_film_host_that_was_handed_over`).
pub(super) fn keep_a_model_warm(
    player: &mut Option<video_playback::PlayerProcess>,
    kind: Option<MediaType>,
) -> bool {
    if kind != Some(MediaType::Model) || pinned() {
        return false;
    }
    let Some(pid) = player.as_ref().map(video_playback::PlayerProcess::id) else {
        return false;
    };
    // The file is the record's key: a f3d draws the file it was launched with and cannot open
    // another, so a viewer held for one file is never served to a hover of another
    // (`the_warm_model_holds`). Read before the process leaves the media.
    let Some(path) = the_hover_players_file(pid) else {
        return false;
    };
    if !the_hover_picture_is_ready(pid) {
        return false;
    }
    let Some(kept) = player.take() else {
        return false;
    };
    // Hide the host (posted when off its thread) and keep it: its registration is what the next
    // hover is shown through, and destroying it would need a new thumbnail registration.
    hide_the_hover_film_host();
    if let Ok(mut slot) = WARM_MODEL.lock() {
        *slot = Some(WarmModel {
            path,
            pid,
            player: kept,
            idle_since: Some(Instant::now()),
        });
    }
    note_pin_trace!(
        "model kept warm pid {pid}: host {:?} off the screen",
        hover_film_host()
    );
    true
}

/// Take the hover's host off screen and drop any retained cover.
///
/// GOTCHA: `ShowWindowAsync` when called off the host's thread — `requests::hide_preview` runs on
/// the Explorer hook's thread, and a synchronous `ShowWindow` there blocks the hook waiting on the
/// loop that owns the window.
pub(super) fn hide_the_hover_film_host() {
    // A model that was the hover's picture starts its TTL here, when it goes off screen: a parked
    // model keeps the clock it already had, and a hide never keeps it alive (`tick_the_warm_model`).
    if let Ok(mut held) = WARM_MODEL.lock() {
        if let Some(warm) = held.as_mut() {
            if warm.idle_since.is_none() {
                warm.idle_since = Some(Instant::now());
            }
        }
    }
    let Some(host) = hover_film_host() else {
        return;
    };
    // Drop the host's retained cover: it is the host's own frame and nothing off screen owes it.
    // A host a pin took over is no longer the hover's (`hover_film_host()` is `None` then), so the
    // early return above leaves the pin's own cover alone (`pin_film_host::put_the_cover_away`).
    pin_film_host::put_the_cover_away();
    if HOVER_FILM_HOST_THREAD.load(Ordering::SeqCst) == unsafe { GetCurrentThreadId() } {
        let _ = unsafe { ShowWindow(host, SW_HIDE) };
    } else {
        let _ = unsafe { ShowWindowAsync(host, SW_HIDE) };
    }
}

/// Put a warm model back at `rect` and show it — the whole of a repeat hover of that model: nothing
/// is launched, adopted or made; the picture is the one the Shell has been composing all along.
///
/// CONTRACT: returns `false` without touching the host when no warm model holds `path` or its
/// picture is not ready (`the_hover_picture_is_ready`).
pub(super) unsafe fn the_warm_model_is_back(path: &Path, rect: ScreenRegion) -> bool {
    let Some(pid) = WARM_MODEL.lock().ok().and_then(|held| {
        held.as_ref()
            .filter(|warm| warm.path == path)
            .map(|warm| warm.pid)
    }) else {
        return false;
    };
    if !the_hover_picture_is_ready(pid) {
        return false;
    }
    unsafe { place_the_hover_film_host(rect) };
    unsafe { set_the_hover_film_host_visible(true) };
    // On screen is not idle: the TTL counts off-screen time, so a re-shown model clears `idle_since`
    // until `hide_the_hover_film_host` stamps it again (`tick_the_warm_model`).
    if let Ok(mut held) = WARM_MODEL.lock() {
        if let Some(warm) = held
            .as_mut()
            .filter(|warm| warm.pid == pid && warm.path == path)
        {
            warm.idle_since = None;
        }
    }
    note_pin_trace!(
        "warm model shown pid {pid} at {}x{}+{}+{}",
        rect.2 - rect.0,
        rect.3 - rect.1,
        rect.0,
        rect.1,
    );
    true
}

/// One tick's work on a warm model: let it go when its player exited or `Engine → F3D TTL` ran out
/// (`the_warm_model_may_be_let_go`); an on-screen model (`idle_since == None`) is never let go by the
/// clock. The let-go is `let_go_of_the_warm_model`.
pub(super) fn tick_the_warm_model() {
    // Read the TTL before taking `WARM_MODEL`: `the_ttl` locks `CONFIG`, and no lock nesting is held
    // across the two (`keep_a_model_warm`).
    let ttl = the_ttl();
    let let_go = {
        let Ok(mut slot) = WARM_MODEL.lock() else {
            return;
        };
        let Some(warm) = slot.as_mut() else {
            return;
        };
        // Let go on `try_wait` exit or the shared `EngineIdle` rule (`the_warm_model_may_be_let_go`,
        // the same rule `mpv_resident` reads); `idle_since == None` (on screen) has no idle time.
        if !matches!(warm.player.try_wait(), Ok(Some(_)))
            && !warm
                .idle_since
                .is_some_and(|since| the_warm_model_may_be_let_go(ttl, since.elapsed()))
        {
            return;
        }
        slot.take()
    };
    let Some(warm) = let_go else {
        return;
    };
    let_go_of_the_warm_model(warm);
}

/// Let go of the warm model without waiting for its TTL: the resume-from-sleep road (`event_loop`).
///
/// WHY: a kept model's picture is a DWM thumbnail registration and a latched "drew" answer, both
/// true of the desktop before sleep and not to be trusted after it — a resumed compositor and
/// graphics device owe that host and latch nothing. The player is ended and the host destroyed; the
/// next hover cold-launches a viewer, the road a player that exited takes (`tick_the_warm_model`).
pub(super) fn release_the_warm_model() {
    let warm = WARM_MODEL.lock().ok().and_then(|mut slot| slot.take());
    let Some(warm) = warm else {
        return;
    };
    let_go_of_the_warm_model(warm);
}

/// Shared tail of `tick_the_warm_model` and `release_the_warm_model`: kill the kept player, forget
/// its record once it is confirmed gone, and destroy the host last.
fn let_go_of_the_warm_model(mut warm: WarmModel) {
    note_pin_trace!("warm model let go pid {}", warm.pid);
    let _ = warm.player.kill();
    // Forget the record only once the player is confirmed gone (bounded wait,
    // `wait_for_the_warm_model_to_go`): a pid left for a process still exiting is one the next
    // start's sweep answers for.
    if wait_for_the_warm_model_to_go(warm.pid) {
        engine_processes::forget(warm.pid);
        ffplay_window::clear_video_process_state(warm.pid);
    }
    // The host goes last so its registration is let go with the window, not before it: a host left
    // standing with no player behind it is a black rectangle the moment anything shows it
    // (`take_down_the_hover_film_host`).
    unsafe { take_down_the_hover_film_host() };
}

/// Wait up to 500 ms (10 ms poll) for the warm model's process to be gone, so its record is
/// forgotten only once the kill was answered; `false` on timeout.
fn wait_for_the_warm_model_to_go(pid: u32) -> bool {
    let deadline = Instant::now() + Duration::from_millis(500);
    loop {
        if !engine_processes::is_running(pid) {
            return true;
        }
        if Instant::now() >= deadline {
            return false;
        }
        std::thread::sleep(Duration::from_millis(10));
    }
}

/// Place the host at `rect` and show it, only when `pid` is the host's player and the Shell has the
/// picture composed in it (`the_hover_picture_is_ready`): the hover's first real frame, on the tick
/// the start wait ends.
///
/// Returns whether the host was shown; `false` leaves the tick's wait running, because a host shown
/// with nothing composed in it is its own black erase (`paint_the_host_behind_the_film`) — the
/// rectangle a model's hover used to appear as. It never waits.
pub(super) unsafe fn reveal_the_hover_film_host(pid: u32, rect: ScreenRegion) -> bool {
    let Some(host) = hover_film_host() else {
        return false;
    };
    // Adopted for this player and composed, not merely a window that exists: the source is the
    // player's own window, and a registration the Shell has not composed yet would show the host
    // empty (`pin_film_thumbnail::the_picture_is_composed_in`).
    if !the_hover_player_is_drawing(pid)
        || !pin_film_thumbnail::the_picture_is_composed_in(host, pid)
    {
        return false;
    }
    unsafe { place_the_hover_film_host(rect) };
    unsafe { set_the_hover_film_host_visible(true) };
    note_pin_trace!(
        "hover host shown {:?} pid {} at {}x{}+{}+{}",
        host,
        pid,
        rect.2 - rect.0,
        rect.3 - rect.1,
        rect.0,
        rect.1,
    );
    true
}

/// Destroy the hover's host and clear its records (`HOVER_FILM_HOST*`); a warm model it holds is
/// killed first. The player's own window outlives the host, so ending the hover's player is the
/// caller's job (`video_playback::kill_player_process` ends it, then calls
/// `take_down_the_hover_film_host_if_it_held`).
pub(super) unsafe fn take_down_the_hover_film_host() {
    // A window belongs to the thread that made it, and only that thread may destroy it or clear the
    // handle: a hover ending on the Explorer hook's thread leaves teardown to the loop's `Hide`,
    // which runs on the host's thread (`requests::hide_preview`); clearing the handle here would
    // lose the only way to find the window again.
    if HOVER_FILM_HOST_THREAD.load(Ordering::SeqCst) != unsafe { GetCurrentThreadId() } {
        // Still take it off screen from here: the hide posts to the host's thread, so the film does
        // not linger between this road and the loop's `Hide`.
        if let Some(host) = hover_film_host() {
            if unsafe { IsWindow(host) }.as_bool() {
                let _ = ShowWindowAsync(host, SW_HIDE);
            } else {
                // The creating thread is gone and the window with it: forget the dead handle rather
                // than answering it as the host to every road that asks.
                forget_the_hover_film_host_that_was_handed_over(host);
            }
        }
        return;
    }
    if let Some(host) = hover_film_host() {
        // A warm model goes with its host: take it out of `WARM_MODEL`, clear the host's player
        // record, and kill it before the window is destroyed — the record is cleared first so the
        // kill's bookkeeping (`ffplay_window::clear_video_process_state` ->
        // `take_down_the_hover_film_host_if_it_held`) finds no host for the warm player and cannot
        // re-enter this function (`keep_a_model_warm`, `tick_the_warm_model`).
        let warm = WARM_MODEL.lock().ok().and_then(|mut held| held.take());
        HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
        if let Some(mut warm) = warm {
            let _ = warm.player.kill();
            engine_processes::forget(warm.pid);
            ffplay_window::clear_video_process_state(warm.pid);
            note_pin_trace!("warm model let go with its host pid {}", warm.pid);
        }
        // ORDER: unregister the DWM thumbnail before destroying its destination HWND, so DWM never
        // holds a dead handle (`pin_film_thumbnail::forget_the_thumbnail_of`).
        pin_film_thumbnail::forget_the_thumbnail_of(host);
        if let Err(err) = DestroyWindow(host) {
            note_pin_trace!("hover film host DestroyWindow failed {:?}: {err:?}", host);
        }
    }
    HOVER_FILM_HOST.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_THREAD.store(0, Ordering::SeqCst);
    if let Ok(mut held) = HOVER_FILM_HOST_PATH.lock() {
        *held = None;
    }
}

/// Owner-aware teardown: destroy the host only when `pid` is the player it was begun for, so a
/// pin's teardown never takes a hover's host and a hover's end never takes the pin's.
pub(super) unsafe fn take_down_the_hover_film_host_if_it_held(pid: u32) {
    if the_hover_player_was_begun_in_the_host(pid) {
        unsafe { take_down_the_hover_film_host() };
    }
}

unsafe fn create() -> Option<HWND> {
    HOVER_FILM_HOST_CLASS_REGISTERED.call_once(|| {
        let hinstance = GetModuleHandleW(None).expect("the module's own handle");
        let class = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(the_default_answer),
            hInstance: hinstance.into(),
            // No background brush: the window procedure paints its own erase — the black band, or
            // the cover a relaunch left standing once a pin owns this window
            // (`the_default_answer`, `pin_film_host::answer_a_host`).
            hbrBackground: HBRUSH(GetStockObject(NULL_BRUSH).0),
            lpszClassName: HOVER_FILM_HOST_CLASS,
            ..Default::default()
        };
        RegisterClassExW(&class);
    });

    let hinstance = GetModuleHandleW(None).ok()?;
    // A black window behind the film and nothing else: no border, no taskbar entry
    // (`WS_EX_TOOLWINDOW`), no activation (`WS_EX_NOACTIVATE`), press-transparent, and disabled (see
    // the module doc). It is created topmost but carries no taskbar button; when a pin promotes it,
    // `pin_film_host::promote_the_hover_film_host` strips the hover-only ex bits and re-enables it.
    // Created off every display without `WS_VISIBLE`: shown only by `reveal_the_hover_film_host` or
    // `video_playback::ensure_video_window_topmost` once `the_hover_picture_is_ready`.
    //
    // `WS_CLIPCHILDREN`, like `pin_real_window::real_pin_style`: the window procedure fills the band
    // behind the film on every erase, and the clip keeps that fill off any child window's area (the
    // film itself is the Shell's thumbnail composed over the host, not a child of it;
    // `pin_film_thumbnail`).
    let host = CreateWindowExW(
        WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TRANSPARENT,
        HOVER_FILM_HOST_CLASS,
        w!("hover film host"),
        WS_POPUP | WS_CLIPCHILDREN,
        -32000,
        -32000,
        1,
        1,
        None,
        None,
        hinstance,
        None,
    )
    .ok()?;

    let _ = EnableWindow(host, false);
    // The taskbar-button hover still is this app's own picture (taken when a pin puts it away into
    // the taskbar): this window is composed of a thumbnail the Shell draws over it, so its own rows
    // are no picture of the film (`pin_taskbar::supply_the_stills_of_this_window`).
    unsafe { pin_taskbar::supply_the_stills_of_this_window(host) };
    HOVER_FILM_HOST.store(host.0 as isize, Ordering::SeqCst);
    HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_THREAD.store(unsafe { GetCurrentThreadId() }, Ordering::SeqCst);
    Some(host)
}
