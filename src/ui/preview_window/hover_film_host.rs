//! The window a hovered film is drawn in: a top-level host of this app's own, so that the
//! hover's picture can be moved into a pin's window later without beginning a second player.
//!
//! **Why it is not the player's own window.** A window of the desktop's cannot be turned into the
//! pin's chrome window without losing it, and the hover wants a destination the Shell can draw a
//! thumbnail into anyway. Both engines make a window of their own — mpv is launched with no `--wid`
//! and FFmpeg's player has no embed switch — and this host is the Shell's destination for a
//! thumbnail of it rather than its parent (see `pin_film_thumbnail`).
//!
//! **Why it is top-level and hidden.** Until the Shell has composed the picture in it, the host
//! draws nothing but black — so it is made off the screen, shown only once the player's source is
//! adopted, and placed at the hover's own box.
//!
//! **Why it is disabled.** A press on the picture is the hover's press, and a disabled window is
//! skipped by `WindowFromPoint`. (The pin's host keeps its presses with a `WM_NCHITTEST` answer
//! instead, because a disabled window cannot be activated or put down and the pair's taskbar button
//! is worn by it — see `pin_film_host::answer_a_host`.) It also never activates: a hover must never
//! take the focus from a file being renamed.
//!
//! The host is still the thing the hover is, and the thing a pin takes up: it is promoted into the
//! pin's host, so the registration the source is drawn with is already in the window that becomes
//! the pin's and a take-up asks neither the player nor the source for anything (see
//! `pin_film_host::promote_the_hover_film_host`).
//!
//! The host belongs to the hover, not to the player: a hover that replaces this one takes the same
//! host when the old player is still in it, and every road that ends the hover takes the host with it
//! (see `kill_player_process`, `hide_preview`, and the loop's `Hide`). A host a pin took up belongs to
//! the pin from then on (see `pin_film_host`).
//!
//! **A model's host outlives its hover, which is the one exception and the whole of `F3D TTL`.** f3d
//! is launched with the file it draws and knows no way to open another, so a kept viewer is only ever
//! the *same* model hovered again — and what that buys is the launch, which is the 200–400 ms a cold
//! viewer takes to put a scene up. So the hover going away hides the host, keeps the player running
//! and the registration in the window, and shows the same host again for the next hover of that file;
//! the kept engine is bounded by `Engine → F3D TTL` and let go with its host, which is the only window
//! it is ever ended through (see `keep_a_model_warm`, `the_warm_model_is_back` and
//! `tick_the_warm_model`). A film keeps the road it always had: mpv's resident keeps the *player*, and
//! the host is made again for the next film.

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

/// The class a hover's film host is made from. A class of its own rather than the pin host's: the
/// two hosts have different parents, different styles and different owners, and only the pin's
/// takes a `WS_CHILD` box.
const HOVER_FILM_HOST_CLASS: windows::core::PCWSTR = w!("RustHoverPreviewHoverFilmHost");

unsafe extern "system" fn the_default_answer(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // **This window can be a pin's host, so it answers everything a pin's host does.** A pin taken up
    // on a hover's running film keeps this window rather than making another one (see `pin_film_host`,
    // `promote_the_hover_film_host`), so the band behind the picture, the cover a relaunch left
    // standing, the Shell's close, the window coming back out of the taskbar and the still its button is
    // drawn of are all one answer shared with the pin's own class (see `answer_a_host`).
    if let Some(answer) = unsafe { pin_film_host::answer_a_host(hwnd, msg, wparam, lparam) } {
        return answer;
    }

    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

/// The host a hovered film is drawn in, and the player this app has begun into it.
static HOVER_FILM_HOST: AtomicIsize = AtomicIsize::new(0);
static HOVER_FILM_HOST_PLAYER: AtomicU32 = AtomicU32::new(0);
/// The file the player in the host was begun for, so that a pin taking the host up can prove the
/// player is the one drawing the film it was given rather than another hover's.
static HOVER_FILM_HOST_PATH: Lazy<Mutex<Option<PathBuf>>> = Lazy::new(|| Mutex::new(None));
/// The thread that made the host, which is the only thread Windows lets destroy it.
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

/// The file the player this host holds was begun for: the path beside the hover's player, or nothing
/// where the host holds another player (see `the_film_the_player_plays`).
pub(super) fn the_hover_players_file(pid: u32) -> Option<PathBuf> {
    if hover_film_host_player() != Some(pid) {
        return None;
    }
    HOVER_FILM_HOST_PATH
        .lock()
        .ok()
        .and_then(|held| held.clone())
}

/// Record the player begun into the hover's host, before it has a window of its own in there.
///
/// **A model kept warm is let go here**, because this is the one moment a *different* player takes the
/// host: the window and its registration are reused rather than made again, and the process behind
/// them is a picture of another file (see `keep_a_model_warm`).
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
    // The record names the new player *before* the old one is ended, so that the kill's own
    // bookkeeping (`clear_video_process_state`) finds a host that is no longer the old player's and
    // leaves this one standing — the host is reused, not replaced, and blowing it up here would be
    // the black rectangle of a window with no registration in it.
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

/// The hover's host, where this player is the one begun into it for this file and is already
/// drawing there: the host a pin can move into its own window instead of beginning a second player.
pub(super) fn the_hover_film_to_adopt(path: &Path) -> Option<HWND> {
    // A film whichever player draws it, and a model if a viewer is here to draw one: the two kinds
    // whose picture is a window of somebody else's, which is the only thing a host can hold (see
    // `the_hover_film_is_kept_in_a_host`).
    let hostable = match current_media_type() {
        Some(MediaType::Video) => matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay),
        Some(MediaType::Model) => f3d_render::available(),
        _ => false,
    };
    if !hostable {
        return None;
    }

    // **The registration follows the host rather than a picture being begun again**: the host is the
    // destination of the Shell's thumbnail of the player's own window, whichever engine made it (see
    // `pin_film_thumbnail` and `pin_film_host::promote_the_hover_film_host`). A hover whose source is
    // not adopted yet is not taken up: there is no picture to move.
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
/// so the hover's own take-down must not destroy it (see `pin_film_host`).
pub(super) fn forget_the_hover_film_host_that_was_handed_over(host: HWND) {
    if hover_film_host() != Some(host) {
        return;
    }
    // **A warm model a pin took up is the pin's the same way the host is**: the process and the
    // registration go with the window, so nothing here ends it — only the record that it was a
    // hover's (see `pin_film_host::promote_the_hover_film_host`).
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

/// Whether this file is a hovered film that a host should hold: mpv's, and FFmpeg's player's while
/// Pin Mode is on. A film pinned from a hover is drawn in a host by then, so a pin's take-up can take
/// the running picture up without beginning a second player; every other route — the engine's own
/// frame, and a pin standing in the preview's window — keeps the window it has.
///
/// It is asked on a video launch only, which is what keeps a sound out: the audio road begins its
/// player through `start_audio_player` and never asks here (see `the_hover_film_to_adopt` for the
/// media-type gate every take-up asks, where the media on screen is the one that decides).
pub(super) fn the_hover_film_is_kept_in_a_host(path: &Path) -> bool {
    !pinned()
        && pin_enabled()
        && (matches!(video_route(path), VideoRoute::Mpv | VideoRoute::Ffplay)
            || (f3d_render::available() && named_as(path, PreviewType::Models)))
}

/// Whether the player this app is holding was begun into the hover's host.
pub(super) fn the_hover_player_was_begun_in_the_host(pid: u32) -> bool {
    pid != 0 && hover_film_host().is_some() && hover_film_host_player() == Some(pid)
}

/// Whether this player has put a picture in the hover's host — the fact a hover's start waits on,
/// and the one that says there is a picture to show rather than a black rectangle.
///
/// **The picture is the source the Shell draws into the host**: the player's own window, adopted and
/// still live (see `pin_film_thumbnail::the_source_is_up`), whichever engine made it.
pub(super) fn the_hover_player_is_drawing(pid: u32) -> bool {
    hover_film_host().is_some()
        && the_hover_player_was_begun_in_the_host(pid)
        && pin_film_thumbnail::the_source_is_up(pid)
}

/// Make the hover's host where there is none, put it at `rect`, and leave it off the screen until
/// the player has drawn into it: the window FFmpeg's child is adopted into, and the destination of
/// mpv's thumbnail.
pub(super) unsafe fn take_up_the_hover_film_host(rect: ScreenRegion) -> Option<HWND> {
    // **A handle to nothing is not answered as the host**: a window belongs to the thread that made
    // it, and one whose thread has gone is destroyed with it (see `take_down_the_hover_film_host`,
    // which forgets the same handle for the same reason).
    let host = match hover_film_host().filter(|host| unsafe { IsWindow(*host) }.as_bool()) {
        Some(host) => host,
        None => unsafe { create()? },
    };
    unsafe { place_the_hover_film_host(rect) };
    Some(host)
}

/// Put the host at the hover's box, without showing it: a move, a relayout or a hover re-shown at
/// another box, with the Shell's picture cropped to it.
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
    // **A picture the Shell is drawing into this host follows the box it is drawn in**, which is the
    // thumbnail's crop re-asked of the film's own source rectangle and nothing of the player's (see
    // `pin_film_thumbnail::the_band_was_placed`). A host with no such picture has nothing to re-point,
    // and nothing of the player's is ever asked for a box on this road.
    pin_film_thumbnail::the_band_was_placed(host);
}

/// Show or hide the hover's host: what a player's first frame is revealed by, and what a hover
/// that is going away (or a player that has not drawn) leaves off the screen.
pub(super) unsafe fn set_the_hover_film_host_visible(visible: bool) {
    if let Some(host) = hover_film_host() {
        let _ = ShowWindow(host, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE });
    }
}

/// The hover's box as the region its host is placed at: the loop keeps a video's place as
/// `(x, y, width, height)` and every window placed from it takes `(left, top, right, bottom)`.
pub(super) fn the_hover_box_as_a_region(box_: (i32, i32, i32, i32)) -> ScreenRegion {
    let (x, y, width, height) = box_;
    (x, y, x + width, y + height)
}

/// Whether this player's picture is drawn in the hover's host **and the Shell has composed it**: the
/// question a hosted start's wait is answered with, and the one a warm model is put back on.
///
/// **It is the same gate on both roads, and a model's half of it is the viewer's own loading report**
/// (`pin_film_thumbnail::the_source_drew`, latched on the record the adoption made): a warm model has
/// already answered it once and answers it for as long as its record stands, so a re-show of a file
/// this app kept costs no wait at all (see `keep_a_model_warm` and `the_warm_model_is_back`).
pub(super) fn the_hover_picture_is_ready(pid: u32) -> bool {
    let Some(host) = hover_film_host() else {
        return false;
    };
    the_hover_player_is_drawing(pid) && pin_film_thumbnail::the_picture_is_composed_in(host, pid)
}

/// **A model kept warm**: the file its scene is of, the f3d whose picture is still in the host, the
/// process it is drawn by, and the clock `Engine → F3D TTL` runs on.
///
/// **The file is what the record is asked by**, because the hover's own record of the player is gone
/// the moment it hides (`current_video_path` is cleared and `VIDEO_PID` is the sweep's): a re-show of
/// the same file has to find this viewer by the one thing that is still true of both.
///
/// The process handle is here rather than in the media the hover dropped because a kept engine is
/// not on screen and is not a hover's any more — but it is still this app's to end, and the handle
/// is what ends it without asking a pid to prove which image it is running.
struct WarmModel {
    path: PathBuf,
    pid: u32,
    player: video_playback::PlayerProcess,
    /// When it last went off the screen, which is when its TTL runs, or `None` while it is the
    /// hover's picture on screen: an active model is never let go by the clock.
    idle_since: Option<Instant>,
}

static WARM_MODEL: Mutex<Option<WarmModel>> = Mutex::new(None);

/// How long a warm model is kept: the tray's `Engine → F3D TTL` (`config::config::EngineIdle`).
fn the_ttl() -> EngineIdle {
    CONFIG
        .lock()
        .map(|config| config.f3d_idle)
        .unwrap_or(EngineIdle::Away)
}

/// Whether a model kept `idle_for` is to be let go, which is the same question every other engine's
/// TTL answers through the shared [`crate::app::afk::engine_is_idle`]: `Away` is the away timer's
/// run clock or the model's own off-screen time reaching that timer, `Never (0 seconds)` lets it go
/// the moment the hover ends, `Indefinitely` never does, and a number of seconds keeps it that long.
pub(super) fn the_warm_model_may_be_let_go(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
}

/// Whether a model is held warm at all: the one question the hover's take-down asks before it
/// destroys the host, because the host *is* the kept picture (see `keep_a_model_warm`).
pub(super) fn a_model_is_kept_warm() -> bool {
    WARM_MODEL.lock().ok().is_some_and(|held| held.is_some())
}

/// Whether this player is the model kept warm, which is what the sweeps that run while nothing is
/// hovered ask before they end a process nobody began for them.
pub(super) fn the_warm_model_is(pid: u32) -> bool {
    pid != 0
        && WARM_MODEL
            .lock()
            .ok()
            .and_then(|held| held.as_ref().map(|warm| warm.pid))
            == Some(pid)
}

/// **Whether this file is the model kept warm**, which is what makes the second hover of it no launch
/// at all: the hover's hide clears its own record of the player (`current_video_path`, `VIDEO_PID`),
/// so a re-show asks this rather than reading a pid that is no longer the hover's (see
/// `should_start_a_hover_player` and `the_warm_model_is_back`).
pub(super) fn the_warm_model_holds(path: &Path) -> bool {
    WARM_MODEL
        .lock()
        .ok()
        .and_then(|held| held.as_ref().map(|warm| warm.path == path))
        .unwrap_or(false)
}

/// **Whether this hover needs a player begun for it at all**, which is the question the launch is
/// made on: a file the hover has no player for, or one whose player has gone.
///
/// **A file a kept model is holding needs none**, whatever the hover's own record says. The hide that
/// ended the last hover clears `current_video_path` and the media the player was in (see
/// `hide_preview`), so the pid the hover road used to ask this by is exactly the thing that is gone —
/// and the answer was a second cold f3d for a file that was already drawn on the screen behind it: two
/// launches and two host shows for one hover, measured (see `keep_a_model_warm`).
pub(super) fn should_start_a_hover_player(
    path: &Path,
    current: Option<&Path>,
    process_running: bool,
) -> bool {
    // Asked before the two hover facts are read: the record's own lock is never held across a
    // question about another record (see `WARM_MODEL`).
    let warm = the_warm_model_holds(path);
    !warm && (current != Some(path) || !process_running)
}

/// **Keep a model's f3d rather than end it**: the whole of what makes a repeat hover of a model one
/// instant transition rather than another cold launch.
///
/// A hover that goes away ends its player (see `kill_player_process`), and for a film that is right:
/// the film is over. A model is a *picture* — a scene drawn into a window nothing moves — so the
/// same f3d can show the same file again for free, and what a repeat hover costs without this is
/// the 200–400 ms a cold viewer takes to come up plus a host made again, which reads as a second
/// hover of a file the user never left.
///
/// **Only a model, only a picture composed, and never under a pin**: a film keeps the road it has
/// (mpv's resident keeps the player, and the media engine has no process at all), and a hosted
/// player a pin has taken up is the pin's — its host is the pin's host by then, and this app no
/// longer holds the window (see `forget_the_hover_film_host_that_was_handed_over`).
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
    // **The file is the record's own key**, so a viewer held for one is never served to a hover of
    // another: a f3d draws the file it was launched with and knows no way to open a second (see
    // `the_warm_model_holds`). Read before the record is taken, and before the process leaves the media.
    let Some(path) = the_hover_players_file(pid) else {
        return false;
    };
    if !the_hover_picture_is_ready(pid) {
        return false;
    }
    let Some(kept) = player.take() else {
        return false;
    };
    // The host goes off the screen and stays: its registration is what the next hover is shown
    // through, and a host destroyed here is a thumbnail registration to make again.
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

/// Take the hover's host off the screen, **posted rather than sent where this is not the thread that
/// made it**: this road runs on the Explorer hook's thread as often as the loop's (see
/// `hide_preview`), and a synchronous `ShowWindow` there is the hook waiting on the loop that owns the
/// window.
pub(super) fn hide_the_hover_film_host() {
    // **A model that was the hover's picture starts its TTL again here**, where it goes off the
    // screen: a parked model keeps the clock it already had and is not kept alive by a hide.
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
    // **The host's retained cover goes with the hide, when it ever held one**: the frame is the
    // cover's own allocation and nothing off the screen owes it (see `pin_film_host::put_the_cover_away`).
    // A host a pin has taken over is no longer the hover's, and the guard above leaves the pin's
    // own cover alone.
    pin_film_host::put_the_cover_away();
    if HOVER_FILM_HOST_THREAD.load(Ordering::SeqCst) == unsafe { GetCurrentThreadId() } {
        let _ = unsafe { ShowWindow(host, SW_HIDE) };
    } else {
        let _ = unsafe { ShowWindowAsync(host, SW_HIDE) };
    }
}

/// Put a warm model back at the hover's box and show it: the one transition a repeat hover of a
/// model is. Nothing is launched, nothing is adopted and nothing is made — the picture is the one
/// the Shell has been composing all along.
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
    // **On screen is not idle**: the TTL counts the time the model is off the screen, so the model
    // shown again is the hover's picture until it is hidden again (see `hide_the_hover_film_host`
    // and `tick_the_warm_model`).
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

/// One pass of the tick's own work on a warm model: the clock `Engine → F3D TTL` runs on, and a
/// player that ended on its own. It is the same road every other kept engine is let go on, and the
/// take-down is the host's own — the process, its record and the registration go together (see
/// `take_down_the_hover_film_host`).
pub(super) fn tick_the_warm_model() {
    // Read before the record is taken: the setting is a lock of its own, and a kept engine's clock is
    // not a reason to hold two (see `keep_a_model_warm`).
    let ttl = the_ttl();
    let let_go = {
        let Ok(mut slot) = WARM_MODEL.lock() else {
            return;
        };
        let Some(warm) = slot.as_mut() else {
            return;
        };
        // A player that came apart is not a picture the next hover can be served by, and one whose
        // TTL has run out is the setting's to end — the two answers the resident's own TTL is read
        // with, asked of the same `EngineIdle`. A model that is the hover's picture on screen has
        // no idle time to expire, whatever the setting says.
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

/// Let go of the model kept warm, if any, without waiting for its TTL: what a resume from sleep
/// asks for.
///
/// **A kept model's picture is a DWM thumbnail registration and a latched "drew" answer**, both
/// true of the desktop before the machine slept and not something to trust after it — a resumed
/// compositor and a graphics device that came back do not owe that host or that latch anything.
/// The player is ended and the host destroyed here; the next hover of the model cold-launches a
/// viewer, which is the same road a player that ended on its own takes (see `tick_the_warm_model`).
pub(super) fn release_the_warm_model() {
    let warm = WARM_MODEL.lock().ok().and_then(|mut slot| slot.take());
    let Some(warm) = warm else {
        return;
    };
    let_go_of_the_warm_model(warm);
}

/// End a kept model's player, forget what remembered it, and take its host down with it: the
/// shared tail of the TTL pass and the resume release (see `tick_the_warm_model`).
fn let_go_of_the_warm_model(mut warm: WarmModel) {
    note_pin_trace!("warm model let go pid {}", warm.pid);
    let _ = warm.player.kill();
    // The record is forgotten only once the player is confirmed gone: a pid left in the record for
    // a process still on its way out is one the next start's sweep still answers for.
    if wait_for_the_warm_model_to_go(warm.pid) {
        engine_processes::forget(warm.pid);
        ffplay_window::clear_video_process_state(warm.pid);
    }
    // The host goes last, so that the registration it holds is let go with the window rather than
    // before it: a host left standing with no player behind it is a black rectangle on the desktop
    // the moment anything shows it (see `take_down_the_hover_film_host`).
    unsafe { take_down_the_hover_film_host() };
}

/// Wait, bounded, for the warm model's process to be gone so its record is only forgotten once
/// the process it names has answered the kill.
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

/// Put the host at `rect` and show it, where this player is the one begun into it and **the Shell
/// has the picture composed in it**: the hover's first real frame, on the tick the start wait ends.
///
/// It answers whether the host is on the screen, and that answer is the whole of what the tick does
/// with a picture that is not ready yet: a host shown with nothing composed in it is its own black
/// erase (see `paint_the_host_behind_the_film`), which is the rectangle a model's hover used to be
/// shown as. The wait it is not.
pub(super) unsafe fn reveal_the_hover_film_host(pid: u32, rect: ScreenRegion) -> bool {
    let Some(host) = hover_film_host() else {
        return false;
    };
    // **Adopted for this player and composed, not merely a window that exists.** The source is a
    // window of the player's own whose thumbnail the Shell draws, and a registration the Shell has
    // not composed yet is a host that would be shown empty (see
    // `pin_film_thumbnail::the_picture_is_composed_in`).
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

/// Destroy the hover's host and forget the player it held. The player's own window outlives the host,
/// so it is also asked to end where the caller has one (see `kill_player_process`).
pub(super) unsafe fn take_down_the_hover_film_host() {
    // A window belongs to the thread that made it. A hover ended from the Explorer hook's thread
    // leaves the host to the loop's own `Hide`, which runs on the host's thread (see
    // `hide_preview`); clearing the handle here would lose the only way to find it again.
    if HOVER_FILM_HOST_THREAD.load(Ordering::SeqCst) != unsafe { GetCurrentThreadId() } {
        // It can still be taken off the screen from here: the hide is posted to the host's own
        // thread, so the film does not linger between this road and the loop's `Hide`.
        if let Some(host) = hover_film_host() {
            if unsafe { IsWindow(host) }.as_bool() {
                let _ = ShowWindowAsync(host, SW_HIDE);
            } else {
                // **The thread that made it has gone, and the window with it**: a handle to nothing
                // is forgotten rather than answered as the host by every road that asks.
                forget_the_hover_film_host_that_was_handed_over(host);
            }
        }
        return;
    }
    if let Some(host) = hover_film_host() {
        // **A model kept warm goes with its host**, which is the one window the engine is let go
        // through: the TTL, another player taking the host, a pin's take-up and the app ending all
        // arrive here (see `keep_a_model_warm` and `tick_the_warm_model`). It is taken out of the
        // record and the player forgotten *before* the window goes, so that the kill's own
        // bookkeeping (`clear_video_process_state`) finds no host for the player and cannot come
        // back through this function.
        let warm = WARM_MODEL.lock().ok().and_then(|mut held| held.take());
        HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
        if let Some(mut warm) = warm {
            let _ = warm.player.kill();
            engine_processes::forget(warm.pid);
            ffplay_window::clear_video_process_state(warm.pid);
            note_pin_trace!("warm model let go with its host pid {}", warm.pid);
        }
        // Unregister DWM thumbnail before destroying its destination HWND so DWM never holds a dead handle.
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

/// Destroy the host only where this player is the one it holds: the owner-aware teardown, so a
/// pin's teardown never takes a hover's host with it and a hover's end never takes the pin's.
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
            // **No background brush, because the window procedure paints its own erase** — black
            // for a hover's band, and the picture a drag holds where a pin took this window up (see
            // `the_default_answer`).
            hbrBackground: HBRUSH(GetStockObject(NULL_BRUSH).0),
            lpszClassName: HOVER_FILM_HOST_CLASS,
            ..Default::default()
        };
        RegisterClassExW(&class);
    });

    let hinstance = GetModuleHandleW(None).ok()?;
    // A black window behind the film and nothing else: no border, no taskbar entry, no activation,
    // no topmost band of its own to give back, and no press of its own — the picture is the Shell's
    // thumbnail of the player's window and a press on it is the hover's press (see the module doc).
    // Made off every display and without `WS_VISIBLE`: it is shown by the tick that finds the
    // player's source adopted.
    //
    // `WS_CLIPCHILDREN` for the same reason the pin's own window wears it: the window procedure
    // fills the band behind the film on every erase, and an erase that is not clipped to the area
    // outside the player's window is that fill drawn over the film at every show and every resize of
    // the band (see `pin_real_window::real_pin_style`).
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
    // The still its button's hover is drawn of is this app's own picture, taken when a pin puts it away
    // into the taskbar: this window is composed of a thumbnail the Shell draws *over* it, so its own
    // rows are no picture of the film (see `pin_taskbar::supply_the_stills_of_this_window`).
    unsafe { pin_taskbar::supply_the_stills_of_this_window(host) };
    HOVER_FILM_HOST.store(host.0 as isize, Ordering::SeqCst);
    HOVER_FILM_HOST_PLAYER.store(0, Ordering::SeqCst);
    HOVER_FILM_HOST_THREAD.store(unsafe { GetCurrentThreadId() }, Ordering::SeqCst);
    Some(host)
}
