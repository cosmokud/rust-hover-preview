//! Player-window management for previews: find a player's top-level window, keep it out of the
//! foreground, post the pause key, and terminate leftover player processes.
//! Covers ffplay, mpv, f3d viewers and hosted film sources (Shell thumbnail road).

use super::pin_trace::note_pin_trace;
use super::*;
use std::collections::HashMap;
use windows::Win32::System::Diagnostics::ToolHelp::{
    CreateToolhelp32Snapshot, Thread32First, Thread32Next, TH32CS_SNAPTHREAD, THREADENTRY32,
};
use windows::Win32::System::Threading::{
    OpenThread, ResumeThread, SuspendThread, THREAD_SUSPEND_RESUME,
};

// Executable names of spawned players: recorded beside a pid (`note_player_process`) so kills
// verify the pid is still that player (`process_image_matches`) and the film window class follows
// the image (`films_window_class_for`). The audio route also uses `FFPLAY_IMAGE_NAME`.
pub(super) const FFPLAY_IMAGE_NAME: &str = "ffplay.exe";
pub(super) const MPV_IMAGE_NAME: &str = "mpv.exe";

// Published handle of the current player's top-level window (ffplay/mpv/f3d); 0 = none or a hosted
// film source (never published; see `pin_film_thumbnail::the_source_window`). Read by
// cursor-over-preview detection, `video_window_for`, `ensure_video_window_topmost` and pin
// geometry; cleared when dead or on player exit.
pub(super) static VIDEO_HWND: AtomicIsize = AtomicIsize::new(0);
// Process id of the current player (0 = none), written with its image by `note_player_process`;
// every kill verifies that image first (`process_image_matches`) — a pid alone names a reused id.
pub(super) static VIDEO_PID: AtomicU32 = AtomicU32::new(0);

/// Cohesive state for the player monitor thread: active process image, per-pid images, eager
/// show watch, warm-resident unlist watch, and suspended players.
///
/// GOTCHA: a kill by pid alone would kill whatever the system has since handed that pid to, so
/// every kill verifies the image name first (`process_image_matches`), and the image verified must
/// be the player actually begun, not the latest: a machine with mpv plays videos through mpv, and
/// an mpv pid checked as `ffplay.exe` is never swept or retired. The audio route's player is
/// FFmpeg's (`ffplay.exe`).
struct PlayerMonitorState {
    /// Image of the player this app last begun, kept for the questions that name no pid.
    process_image: &'static str,
    /// Image each noted player was begun under, by pid, so an old player is verified as its own
    /// image rather than as whatever was begun after it.
    player_images: HashMap<u32, &'static str>,
    /// Eager-show marker `(pid, begun, for_a_hover)` written by `note_a_player_about_to_show`
    /// (hover, pin and resident launches); cleared by `forget_the_player_awaiting_its_show`,
    /// expired by `the_player_awaiting_its_show` after `PLAYER_BEFORE_THE_SHOW_WAIT`.
    ///
    /// WHY before the show: a window is activated by the show, not by anything done after it. mpv
    /// shows its own window as soon as it has opened the file, so ordinary passes then find a
    /// window that already took the foreground (`apply_noactivate_to_hwnd`). The eager pass puts
    /// `eager_ex_style` (`WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW`) on the film window the moment it
    /// exists, so the show can neither activate nor list it (`style_the_window_before_the_show`).
    /// Both roads (hover and pin) write it; `for_a_hover` is only what the trace names the road by
    /// (`pin_lifecycle::a_hand_back_goes_to`) — a launch that activated itself takes the front off
    /// the listing the click was made in and gives it to a window the pin then hides. If the player
    /// never makes a window the marker expires and the monitor keeps its normal cadence (see
    /// `a_player_awaits_its_show`, `BeforeTheShow`).
    player_before_show: Option<(u32, Instant, bool)>,
    /// `(pid, begun)` of a player window still to be stripped from the Shell's lists; written by
    /// `note_a_window_to_unlist`, used only for the warm resident (see there for why it has its
    /// own road).
    window_to_unlist: Option<(u32, Instant)>,
    /// `(pid, threads)` per player suspended by `suspend_player_threads`, so a refused kill can
    /// resume it (`terminate_player_pid` -> `resume_suspended_player`).
    suspended_players: Vec<(u32, usize)>,
}

/// Bound on `PlayerMonitorState::player_images` entries: `note_player_process` prunes once the map
/// has reached it (see `prune_player_images`).
const MAX_PLAYER_IMAGES: usize = 32;

static PLAYER_MONITOR: Lazy<Mutex<PlayerMonitorState>> = Lazy::new(|| {
    Mutex::new(PlayerMonitorState {
        process_image: FFPLAY_IMAGE_NAME,
        player_images: HashMap::new(),
        player_before_show: None,
        window_to_unlist: None,
        suspended_players: Vec::new(),
    })
});

#[cfg(test)]
#[allow(dead_code)]
pub(super) fn reset_player_monitor_state() {
    VIDEO_HWND.store(0, Ordering::SeqCst);
    VIDEO_PID.store(0, Ordering::SeqCst);
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.process_image = FFPLAY_IMAGE_NAME;
        state.player_images.clear();
        state.player_before_show = None;
        state.window_to_unlist = None;
        state.suspended_players.clear();
    }
}

/// Drop `player_images` entries whose process is gone (`engine_processes::is_running`), always
/// keeping `keep`; if the map is still `>= MAX_PLAYER_IMAGES` after that (all pids alive), only
/// `keep` stays.
fn prune_player_images(images: &mut HashMap<u32, &'static str>, keep: u32) {
    images.retain(|pid, _| *pid == keep || engine_processes::is_running(*pid));
    if images.len() >= MAX_PLAYER_IMAGES {
        images.retain(|pid, _| *pid == keep);
    }
}

/// Record the player this app has just begun: `VIDEO_PID`, the latest image
/// (`PlayerMonitorState::process_image`), and the image for `pid`.
/// CONTRACT: `pid == 0` names the latest image and no process and clears the per-pid map (tests use
/// it to stand a player in for nothing); prunes first when the map is at `MAX_PLAYER_IMAGES`;
/// always refreshes `A_PLAYER_MAY_BE_RUNNING`.
pub(super) fn note_player_process(pid: u32, image: &'static str) {
    VIDEO_PID.store(pid, Ordering::SeqCst);

    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.process_image = image;
        if pid == 0 {
            // A zero id is a test standing a player in for nothing: it names the latest image and
            // no process, so the per-pid bookkeeping starts over rather than keeping stale ids.
            state.player_images.clear();
        } else {
            if state.player_images.len() >= MAX_PLAYER_IMAGES {
                prune_player_images(&mut state.player_images, pid);
            }
            state.player_images.insert(pid, image);
        }
    }

    refresh_a_player_may_be_running();
}

/// Forget the image noted for `pid` (no-op for pid 0); owned by a call that has confirmed the
/// player gone.
pub(super) fn clear_player_image(pid: u32) {
    if pid == 0 {
        return;
    }
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.player_images.remove(&pid);
    }
}

/// Image name `pid` was begun under, where this run noted one; `pid == 0` answers the latest image
/// (`video_process_image`), the fallback for callers that name no pid (`player_image_or_latest`).
pub(super) fn video_process_image_for(pid: u32) -> Option<&'static str> {
    if pid == 0 {
        return Some(video_process_image());
    }
    PLAYER_MONITOR
        .lock()
        .ok()
        .and_then(|state| state.player_images.get(&pid).copied())
}

/// Image a player pid is treated as for the f3d width filter, frame strip and `player_order`: its
/// own where noted, else the latest begun (`video_process_image`).
fn player_image_or_latest(pid: u32) -> &'static str {
    video_process_image_for(pid).unwrap_or_else(video_process_image)
}

/// Publish `A_PLAYER_MAY_BE_RUNNING`: true while `VIDEO_PID` is nonzero or a relaunch has a player
/// parked in `VIDEO_RETIREMENT` (`video_retire::a_player_is_parked`). The Explorer hook
/// (`src/shell/explorer_hook/main_loop.rs`) sends its stray-player sweep only while some viewer of
/// the run answered yes (see `src/app/seam.rs::A_PLAYER_MAY_BE_RUNNING`).
pub(super) fn refresh_a_player_may_be_running() {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    crate::app::seam::publish_a_player_may_be_running(pid != 0 || a_player_is_parked());
}

/// Image of the player this app last begun (`PlayerMonitorState::process_image`); falls back to
/// `FFPLAY_IMAGE_NAME` if the monitor lock fails.
pub(super) fn video_process_image() -> &'static str {
    PLAYER_MONITOR
        .lock()
        .map(|state| state.process_image)
        .unwrap_or(FFPLAY_IMAGE_NAME)
}

/// Queue `level` (`0..=100`) for the mixer session of the FFmpeg player on screen, where that is
/// the player there (`audio_session::ask_the_mixer`, non-blocking, `pid == 0` ignored).
///
/// CONTRACT: gated by `ffplay_holds_the_level` — the image for `VIDEO_PID` is `FFPLAY_IMAGE_NAME`
/// (mpv and the media engine take a level another way) and the media holds a running player
/// (`media_player_is_running`, a pid left behind by an ended player is not written to).
/// Nothing is begun, ended, reaped or restarted here.
pub(super) fn ask_the_ffplay_its_level(level: u32) {
    if !ffplay_holds_the_level() {
        return;
    }

    audio_session::ask_the_mixer(VIDEO_PID.load(Ordering::SeqCst), level);
}

/// Whether a level can be written to the on-screen player's mixer session: the image for `VIDEO_PID`
/// is `FFPLAY_IMAGE_NAME` and the media holds a player that has not ended
/// (`media_player_is_running`, no exit state cleared; see `ask_the_ffplay_its_level`).
pub(super) fn ffplay_holds_the_level() -> bool {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    video_process_image_for(pid) == Some(FFPLAY_IMAGE_NAME) && media_player_is_running()
}

/// Whether `CURRENT_MEDIA` holds a player process that has not ended, asked **without reaping** it.
///
/// WHY: `is_video_process_running` clears `media.video_process` (and `VIDEO_PID`, the image record,
/// the engine-process entry) the moment the child has exited. `ffplay_holds_the_level` is a
/// predicate the tick's volume path asks (`pin_level_is_immediate`); when it reaped an exited
/// ffplay sound, `audio_engine::wrap_audio_player` then saw `media.video_process == None` and never
/// applied `End of File` — the pinned sound stayed at its end forever (card `4:29 / 4:29` frozen at
/// the last played second, full bar, silence, no jump). The reaper has no business in a question;
/// only the pass-end/owner paths may clear an exited player.
fn media_player_is_running() -> bool {
    CURRENT_MEDIA.lock().ok().is_some_and(|media| {
        media.as_ref().is_some_and(|media| {
            media
                .video_process
                .as_ref()
                .is_some_and(|process| process.is_running())
        })
    })
}

/// Image name the player of `route` is begun, recorded and verified under.
/// WHY exhaustive match: a new `VideoRoute` must be answered for rather than inheriting FFmpeg's
/// name from a fallback arm; `NoPreview` begins no player and maps to `FFPLAY_IMAGE_NAME`.
pub(super) fn player_image(route: VideoRoute) -> &'static str {
    match route {
        VideoRoute::Mpv => MPV_IMAGE_NAME,
        VideoRoute::Ffplay | VideoRoute::MediaEngine | VideoRoute::NoPreview => FFPLAY_IMAGE_NAME,
    }
}
// Single-spawn guard for the style-monitor thread: CAS false->true before spawn, reset to false
// when the loop exits.
pub(super) static NOACTIVATE_MONITOR_STARTED: AtomicBool = AtomicBool::new(false);
// Set on PBT_APMRESUMEAUTOMATIC/PBT_APMRESUMESUSPEND (`src/ui/preview_window/window_proc.rs`,
// WM_POWERBROADCAST); consumed and cleared by the main loop (`event_loop.rs`), which resets
// preview/DWM state.
pub(super) static RESUME_FROM_SLEEP: AtomicBool = AtomicBool::new(false);
// Set on WM_DISPLAYCHANGE / WM_DPICHANGED (`src/ui/preview_window/window_proc.rs`) after the old
// frame is discarded or a pin resynced; consumed by the loop (`event_loop.rs`), which re-boxes a pin
// (`replace_pinned_window`) or replays the hover at the pointer — only when no newer message or
// `pin_request` is pending and no pin drag is live, else left set for the next tick.
pub(super) static DISPLAY_RESET: AtomicBool = AtomicBool::new(false);

/// lParam payload for `enum_windows_callback`: target pid, best (largest-area) window found, and
/// its area (`UNIT`: px²).
pub(super) struct EnumWindowsData {
    pub(super) target_pid: u32,
    pub(super) found_hwnd: HWND,
    pub(super) best_area: i64,
}

/// `EnumWindows` callback picking the largest visible, unowned, non-empty top-level window of
/// `EnumWindowsData::target_pid`; skips other pids, invisible windows, owned windows, failing
/// `GetWindowRect` and zero-area windows.
///
/// GOTCHA: for `f3d.exe` windows narrower than `MIN_A_MODELS_WINDOW_WIDTH` are refused (see
/// `f3d_player::the_picture_window`).
/// SAFETY: `lparam` must be a valid `*mut EnumWindowsData` alive for the `EnumWindows` call;
/// always returns `TRUE` so enumeration visits every window.
pub(super) unsafe extern "system" fn enum_windows_callback(
    hwnd: HWND,
    lparam: LPARAM,
) -> windows::Win32::Foundation::BOOL {
    let data = &mut *(lparam.0 as *mut EnumWindowsData);
    let mut window_pid: u32 = 0;
    GetWindowThreadProcessId(hwnd, Some(&mut window_pid));

    if window_pid != data.target_pid {
        return windows::Win32::Foundation::BOOL(1);
    }

    // Visible, unowned top-level windows only (skip hidden and owned/popups behind an owner).
    if !IsWindowVisible(hwnd).as_bool() {
        return windows::Win32::Foundation::BOOL(1);
    }

    if let Ok(owner) = GetWindow(hwnd, GW_OWNER) {
        if !owner.is_invalid() {
            return windows::Win32::Foundation::BOOL(1);
        }
    }

    let mut rect = RECT::default();
    if GetWindowRect(hwnd, &mut rect).is_err() {
        return windows::Win32::Foundation::BOOL(1);
    }

    let width = (rect.right - rect.left).max(0) as i64;
    let height = (rect.bottom - rect.top).max(0) as i64;
    let area = width * height;
    if area <= 0 {
        return windows::Win32::Foundation::BOOL(1);
    }

    // GOTCHA: f3d 4.0.1 makes transient `vtkOpenGL` windows while starting (120x0 and 300x300
    // measured; see `f3d_player::the_picture_window`) before the requested one; a viewer window
    // narrower than `MIN_A_MODELS_WINDOW_WIDTH` is never the picture. Every player window this app
    // asks for is wider than that at any preview box.
    if player_image_or_latest(data.target_pid) == crate::formats::f3d_render::F3D_NAME
        && width < MIN_A_MODELS_WINDOW_WIDTH
    {
        return windows::Win32::Foundation::BOOL(1);
    }

    // Largest area wins; `>` keeps the first seen on ties (`EnumWindows` z-order).
    if area > data.best_area {
        data.best_area = area;
        data.found_hwnd = hwnd;
    }

    windows::Win32::Foundation::BOOL(1)
}

/// Extended styles this app asserts on a player's own window every pass it finds it.
///
/// One function because the same list is asserted from two roads — the monitor thread (cadence
/// from `the_monitor_wait`, 5–100 ms) and the tick's `ensure_video_window_topmost` — and a list
/// written out twice drifts.
///
/// CONTRACT: ORs in `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT`; sets
/// `WS_EX_TOPMOST` only when `!pinned() || pin_holds_the_front()`, clears it otherwise; returns
/// `current` unchanged for a pin-hosted player (`pin_film_host::the_pinned_player_was_begun_in_the_host`),
/// whose source style is `pin_film_thumbnail::source_ex_style`.
///
/// WHY `WS_EX_TRANSPARENT`: a video pin's band is alpha zero, so a click on it would reach the
/// player's window underneath; ffplay's `left double-click toggle full screen` is compiled in and
/// no option unbinds it (`-draw_mouse 0` hides the pointer only; verified on ffplay 9.0.2), so a
/// hand on the band entered fullscreen + relative-mouse mode. Trade: the player's own pointer
/// bindings are lost (the band is this app's chrome; its bar carries a working seek).
/// WHY not `WS_EX_LAYERED`: a layered window draws from `UpdateLayeredWindow`, while the player
/// (SDL for ffplay, mpv's own surface) paints and swaps itself — a video that stopped rendering
/// is worse than a click falling through to the desktop.
pub(super) fn player_ex_style_for(current: isize) -> isize {
    // A film drawn through the pin's host wears none of this: its source is styled by
    // `pin_film_thumbnail::adopt_the_source` (`source_ex_style`: invisibility + press-through) and
    // answered by the host (see `pin_film_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        return current;
    }

    let mut style = current
        | WS_EX_NOACTIVATE.0 as isize
        | WS_EX_TOOLWINDOW.0 as isize
        | WS_EX_TRANSPARENT.0 as isize;
    if !pinned() || pin_holds_the_front() {
        style |= WS_EX_TOPMOST.0 as isize;
    } else {
        style &= !(WS_EX_TOPMOST.0 as isize);
    }
    style
}

/// Width (px) below which `enum_windows_callback` refuses a candidate window for a model's viewer
/// (`f3d_render::F3D_NAME`): f3d's transient startup windows are narrower (see `f3d_player`).
pub(super) const MIN_A_MODELS_WINDOW_WIDTH: i64 = 200;

/// Host window (`pin_film_host::film_host` or `hover_film_host::hover_film_host`) recorded as
/// holding `pid`; None for pid 0 or when neither host names it.
///
/// A hosted player is adopted as the picture from the window the player made for itself — no
/// player draws into a window of this app's — and the host shows it through the Shell's thumbnail
/// (see `pin_film_thumbnail`).
pub(super) fn host_for_a_hosted_player(pid: u32) -> Option<HWND> {
    if pid == 0 {
        return None;
    }
    if pin_film_host::hosted_player_pid() == Some(pid) {
        return pin_film_host::film_host();
    }
    if hover_film_host::hover_film_host_player() == Some(pid) {
        return hover_film_host::hover_film_host();
    }
    None
}

/// Style and raise a player's known window (`hwnd`); false when the player is hosted (nothing
/// styled or published).
///
/// ORDER: hosted guard (return false) -> publish `VIDEO_HWND` -> strip f3d frame if the image is
/// `f3d_render::F3D_NAME` -> `player_order` -> write `player_ex_style_for` -> give the foreground
/// back (`pin_lifecycle::give_the_foreground_back_from`) -> collapsed pin: hide and return true ->
/// `PlayerOrder::Leave`: return true (no raise) -> `place_player_window` (raise, re-raise pin) +
/// `ShowWindow(SW_SHOWNOACTIVATE)`.
/// SAFETY: `hwnd` must be a valid window handle of the pid being styled; calls only read/write
/// that window's style and placement.
pub(super) unsafe fn apply_noactivate_to_hwnd(hwnd: HWND) -> bool {
    // Hosted player windows are neither styled nor published here: the host draws the source via
    // the Shell's thumbnail and owns its style and placement (see `player_ex_style_for`,
    // `place_player_window`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host()
        || hover_film_host::the_hover_player_was_begun_in_the_host(VIDEO_PID.load(Ordering::SeqCst))
    {
        return false;
    }

    // Publish the handle for cursor-over-preview detection, `video_window_for` and pin geometry.
    VIDEO_HWND.store(hwnd.0 as isize, Ordering::SeqCst);

    let mut window_pid = 0u32;
    GetWindowThreadProcessId(hwnd, Some(&mut window_pid));
    let image = player_image_or_latest(window_pid);

    // GOTCHA: f3d has no flag for a chrome-less window (`f3d_player::strip_the_frame`) and may
    // reassert its frame; strip it on every pass or a title bar sits over the preview.
    if image == crate::formats::f3d_render::F3D_NAME {
        unsafe { f3d_player::strip_the_frame(hwnd) };
    }

    // Raise/hold-off decision (see `video_playback::player_order`); the style below is written
    // regardless so `WS_EX_NOACTIVATE` is always reasserted.
    let order = player_order(
        image,
        pinned(),
        pin_chrome_up(),
        pin_volume_open(),
        pin_menu_open(),
    );

    // Reassert extended style: NOACTIVATE | TOOLWINDOW | TRANSPARENT always, TOPMOST per pinned
    // state (see `player_ex_style_for`).
    let current_style = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
    SetWindowLongPtrW(hwnd, GWL_EXSTYLE, player_ex_style_for(current_style));

    // GOTCHA: the style only stops future activation. The activation already taken when the player
    // opened its window leaves it holding the foreground, which `key_input::pin_owns_caret` matches
    // against the pin's published `video` handle — a standing pin then answers every `Space`
    // pressed anywhere. Give the foreground back (see `pin_lifecycle::a_players_foreground_goes_to`).
    pin_lifecycle::give_the_foreground_back_from(hwnd);

    // CONTRACT: the style is asserted on every pass; the raise is held off (return true) when
    // `player_order` answers `PlayerOrder::Leave` — `pin_chrome_up() || pin_volume_open() ||
    // pin_menu_open()`. The style must still be written while held off: the player creates its
    // window without `WS_EX_NOACTIVATE`, and this is the only road that puts it on.
    // WHY hold the raise: the monitor calls this every pass (`the_monitor_wait`, 5/20/100 ms)
    // while a film plays, not only the tick, and `f3d_player::show_the_window` is the other caller
    // for a model viewer, so a raise here puts the film window over the pin's own window and
    // buries an open volume popup, a showing strip of the pin's chrome (`pin_overlay_chrome`) or
    // the card's menu panel (`pin_menu_window`). Nothing re-raises on the way out: the popup close
    // lets the next tick's raise settle it (`set_pin_volume_open` raises only on open), a strip is
    // raised by the tick's chrome block, the menu is raised by `render_pin_menu`; the next raise
    // through here settles the order.
    // mpv's film also holds its own band while these are up (`--ontop`, see `mpv_args`); a moved
    // band is placed without a raise (`pin_lifecycle::ensure_pinned_sibling_box`).
    //
    // ORDER: collapsed pin is checked first — its film is hidden (`SW_HIDE`) on every pass, not
    // merely left unraised. A player begun behind the bubble (a walk landing on a file while
    // collapsed) would otherwise stand chrome-less on the desktop at the bubble's old band beside
    // the bubble painting the same film from file frames (`hide_pinned_windows` runs once at the
    // collapse, so nothing hides a window that arrives later). This pass runs on the monitor cadence
    // and finds the window as soon as the player creates it (after reading the file header; the
    // launch has only the pid), so the film stays off screen while the pin is a bubble, however
    // often the player shows its own window again.
    if pin_is_collapsed() {
        let _ = ShowWindow(hwnd, SW_HIDE);
        return true;
    }

    if order == PlayerOrder::Leave {
        return true;
    }

    // Raise the window (topmost, or directly below the pin; `place_player_window`) and re-raise the
    // pin over it where one stands, so the pin's chrome and the press on the picture stay on top.
    place_player_window(
        hwnd,
        order,
        (0, 0, 0, 0),
        SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW,
    );
    let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
    true
}

/// Find `pid`'s player window and run the no-activate pass on it.
/// CONTRACT: true when a window was found and handled (`apply_noactivate_to_hwnd`: styled, hidden
/// for a collapsed pin, or left unraised by `player_order`); false when no window was found yet or
/// the player is hosted (`host_for_a_hosted_player` branch adopts/hands over the source and returns
/// false).
/// GOTCHA: hosted players never publish `VIDEO_HWND` (see `host_for_a_hosted_player`,
/// `pin_film_thumbnail::the_source_window`).
/// SAFETY: no caller precondition; handles come from the cached `VIDEO_HWND` (`IsWindow`-checked)
/// or `EnumWindows` for `pid`.
pub(super) unsafe fn try_apply_noactivate_style(pid: u32) -> bool {
    // A hosted player's window is a desktop window kept so: no player draws into a window of this
    // app's (mpv has no `--wid`, FFmpeg's player has no embed switch), so the window under `pid` is
    // the film's own and the host shows it via the Shell's thumbnail (see `pin_film_thumbnail`).
    if let Some(host) = host_for_a_hosted_player(pid) {
        // GOTCHA: the source is adopted once; the host is whichever shows the film — the pin's or
        // the hover's the pin will take up (`hover_film_host`) — so pinning re-points the same
        // picture rather than starting a second player. `the_source_is_up(pid)` false means this
        // pid's picture is not the recorded one (a window that replaced itself is a new source):
        // search and call `pin_film_thumbnail::adopt_the_source` (new registration, old dropped).
        if !pin_film_thumbnail::the_source_is_up(pid) {
            let mut data = EnumWindowsData {
                target_pid: pid,
                found_hwnd: HWND::default(),
                best_area: 0,
            };
            let _ = EnumWindows(
                Some(enum_windows_callback),
                LPARAM(&mut data as *mut EnumWindowsData as isize),
            );
            if !data.found_hwnd.is_invalid() {
                unsafe { pin_film_thumbnail::adopt_the_source(data.found_hwnd, pid, host) };
            }
        } else {
            // Drift pass that keeps the source invisible: adoption sets the style once, but a
            // player can come back from a video-output reinit without its layered bit/alpha, and a
            // same-handle window is never adopted again (`pin_film_thumbnail::keep_the_source_invisible`).
            unsafe { pin_film_thumbnail::keep_the_source_invisible() };
            // Drift pass that makes the one placement once the player answers the film's own size:
            // the player opens the file after its window exists
            // (`pin_film_thumbnail::place_the_source_when_the_player_answers`).
            pin_film_thumbnail::place_the_source_when_the_player_answers(host);
            // Drift pass that swaps a replacement source in only once it can draw what it was
            // placed for; until then the standing registration keeps drawing the old window
            // (`pin_film_thumbnail::hand_the_picture_over`).
            pin_film_thumbnail::hand_the_picture_over(host);
        }
        return false;
    }

    // GOTCHA: reuse the cached `VIDEO_HWND` only while `IsWindow` and its owning pid == `pid`;
    // otherwise clear and re-enumerate. The cache is needed because this runs on the monitor
    // cadence (`the_monitor_wait`, 5–100 ms) and on the tick; a player that recreates its window
    // (ffplay, mpv on VO reinit) leaves a dead cached handle.
    let cached = VIDEO_HWND.load(Ordering::SeqCst);
    if cached != 0 {
        let hwnd = HWND(cached as *mut std::ffi::c_void);
        if IsWindow(hwnd).as_bool() {
            let mut window_pid: u32 = 0;
            GetWindowThreadProcessId(hwnd, Some(&mut window_pid));
            if window_pid == pid {
                return apply_noactivate_to_hwnd(hwnd);
            }
        }
        VIDEO_HWND.store(0, Ordering::SeqCst);
    }

    let mut data = EnumWindowsData {
        target_pid: pid,
        found_hwnd: HWND::default(),
        best_area: 0,
    };

    let _ = EnumWindows(
        Some(enum_windows_callback),
        LPARAM(&mut data as *mut EnumWindowsData as isize),
    );

    if !data.found_hwnd.is_invalid() {
        return apply_noactivate_to_hwnd(data.found_hwnd);
    }

    VIDEO_HWND.store(0, Ordering::SeqCst);
    false
}

/// Start the singleton no-activate monitor thread (`NOACTIVATE_MONITOR_STARTED` CAS guard). Each
/// pass unlists the awaited window (`unlist_the_awaited_window`), runs the eager before-show style
/// for the awaited pid (`style_the_window_before_the_show`) and re-asserts the player's style
/// (`try_apply_noactivate_style`) while `RUNNING`.
///
/// Cadence with a pid: `the_monitor_wait` — 5 ms while `elapsed < 250 ms` or any of (relaunch in
/// flight while pinned and not collapsed, a picture owed its answer, an awaited show, an awaited
/// unlist), 20 ms while `elapsed < 2 s`, else 100 ms. With no pid but an awaited unlist:
/// `A_WINDOW_COMING_MS` (5 ms). With no pid and nothing awaited: untimed wait on
/// `NOACTIVATE_WAKE`, signalled by a player launch (`set_noactivate_for_process`) and unlist
/// requests (`note_a_window_to_unlist`); a hand-over racing the wait is caught by the next pass's
/// timeout (or the `NOACTIVATE_IDLE_WAIT_MS` sleep when event creation failed).
///
/// GOTCHA: returns immediately under `cfg!(test)` — a test run keeps no monitor thread, since the
/// monitor is process-wide and would act on whatever window its pid names (in a test, another
/// test's window). Tests call the passes by hand (`try_apply_noactivate_style`,
/// `style_the_window_before_the_show`).
pub(super) fn ensure_noactivate_monitor() {
    if cfg!(test) {
        return;
    }

    if NOACTIVATE_MONITOR_STARTED
        .compare_exchange(false, true, Ordering::AcqRel, Ordering::Acquire)
        .is_err()
    {
        return;
    }

    std::thread::spawn(|| {
        let mut monitored_pid: u32 = 0;
        let mut pid_started = Instant::now();

        while RUNNING.load(Ordering::Acquire) {
            let pid = VIDEO_PID.load(Ordering::Acquire);
            // Take a window that must never wear a taskbar button out of the Shell's lists from its
            // first appearance, whether or not a film is shown in it: the warm resident is a real
            // top-level window with no file in it, and a `No file` button is not the user's ask
            // (see `unlist_the_awaited_window`, `mpv_resident`).
            let a_window_waits_to_be_unlisted = unsafe { unlist_the_awaited_window() };

            if pid != monitored_pid {
                monitored_pid = pid;
                pid_started = Instant::now();
                if pid == 0 {
                    VIDEO_HWND.store(0, Ordering::SeqCst);
                }
            }

            // Eager before-show pass for the awaited player (hover and pin launches both write the
            // marker; see `note_a_player_about_to_show`, `eager_ex_style`): the show is what
            // activates a player's window, so the style must be on before anyone shows it.
            let eager = (pid != 0)
                .then(|| the_player_awaiting_its_show(Instant::now()))
                .flatten();

            if pid != 0 {
                if eager.is_some_and(|(awaited, _)| awaited == pid) {
                    let road = match eager {
                        Some((_, true)) => "hover",
                        _ => "pin",
                    };
                    match unsafe { style_the_window_before_the_show(pid) } {
                        BeforeTheShow::NotYet => {}
                        BeforeTheShow::Styled => {
                            note_pin_trace!("{road} no-activate pid {pid} styled before the show");
                            forget_the_player_awaiting_its_show();
                        }
                        BeforeTheShow::ShownFirst => {
                            note_pin_trace!(
                                "{road} no-activate pid {pid} lost the race (visible already)"
                            );
                            forget_the_player_awaiting_its_show();
                        }
                    }
                }

                unsafe {
                    let _ = try_apply_noactivate_style(pid);
                }

                let elapsed = pid_started.elapsed();
                // A pending relaunch's replacement window is looked for at the start cadence, not
                // idle: the cover is already up (`pin_playback::relaunch_pinned_player`), and the
                // pass that finds the window is the pass that ends the cover. Bounded by
                // `VIDEO_START_WAIT_SECS`; costs nothing while no relaunch is in flight.
                let launching = elapsed < Duration::from_secs(VIDEO_START_WAIT_SECS)
                    && pinned()
                    && !pin_is_collapsed()
                    && pin_playback::a_relaunch_is_in_flight();
                // A source whose player has not yet answered with the client its window is at is
                // also polled at the start cadence: a pin carried to a display of another scale
                // needs its crop to follow the player's catch-up (see
                // `pin_film_thumbnail::the_pictures_area`).
                let catching_up = pin_film_thumbnail::a_picture_is_owed_its_answer();
                // A player awaiting its show is also polled at the start cadence, whatever its age.
                wait_for_noactivate_wake(Some(the_monitor_wait(
                    elapsed,
                    launching || catching_up || eager.is_some() || a_window_waits_to_be_unlisted,
                )));
            } else if a_window_waits_to_be_unlisted {
                // A window awaiting unlist is polled at the start cadence: it is a player's first
                // quarter second, and the bit must be on it before the player shows it (see
                // `A_WINDOW_COMING_MS`).
                wait_for_noactivate_wake(Some(A_WINDOW_COMING_MS));
            } else {
                // Nothing playing: untimed wait on `NOACTIVATE_WAKE`, signalled by a player launch
                // (`set_noactivate_for_process`).
                wait_for_noactivate_wake(None);
            }
        }

        NOACTIVATE_MONITOR_STARTED.store(false, Ordering::Release);
    });
}

/// Fallback wait (ms) when `NOACTIVATE_WAKE` could not be created: bounded so the monitor still
/// notices `RUNNING` going false.
pub(super) const NOACTIVATE_IDLE_WAIT_MS: u64 = 500;

/// Monitor wait (ms) before its next look at the player: `A_WINDOW_COMING_MS` (5) while
/// `elapsed < 250 ms` or `launching`; 20 while `< 2 s`; 100 after (see `ensure_noactivate_monitor`).
pub(super) fn the_monitor_wait(elapsed: Duration, launching: bool) -> u64 {
    if elapsed < Duration::from_millis(250) || launching {
        A_WINDOW_COMING_MS
    } else if elapsed < Duration::from_secs(2) {
        20
    } else {
        100
    }
}

/// How long a player's window is waited for, counted from the launch: a player that has made no
/// window in this long is one whose show the eager pass has missed anyway.
/// UNIT: `Duration::from_millis(2000)`.
pub(super) const PLAYER_BEFORE_THE_SHOW_WAIT: Duration = Duration::from_millis(2000);

/// Record `pid` as a player whose window is to be styled before it is shown (`for_a_hover` only
/// picks the trace road); overwrites `PlayerMonitorState::player_before_show`.
/// f3d's launch calls this too, but the eager class filter matches only `mpv`/`SDL_app`, so a
/// viewer's marker expires unread (its window is `vtkOpenGL`; non-hosted viewers are styled by
/// `f3d_player::show_the_window` via `apply_noactivate_to_hwnd`).
pub(super) fn note_a_player_about_to_show(pid: u32, for_a_hover: bool) {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.player_before_show = Some((pid, Instant::now(), for_a_hover));
    }
}

/// Filter `held` at `now`: `(pid, for_a_hover)` while `now - begun < PLAYER_BEFORE_THE_SHOW_WAIT`
/// (strict), else None.
pub(super) fn a_player_awaits_its_show(
    held: Option<(u32, Instant, bool)>,
    now: Instant,
) -> Option<(u32, bool)> {
    held.filter(|(_, begun, _)| now.saturating_duration_since(*begun) < PLAYER_BEFORE_THE_SHOW_WAIT)
        .map(|(pid, _, for_a_hover)| (pid, for_a_hover))
}

/// Current marker in `PLAYER_MONITOR`, filtered at `now`; one past `PLAYER_BEFORE_THE_SHOW_WAIT` is
/// cleared here and answers None.
pub(super) fn the_player_awaiting_its_show(now: Instant) -> Option<(u32, bool)> {
    let mut state = PLAYER_MONITOR.lock().ok()?;
    let player = a_player_awaits_its_show(state.player_before_show, now);
    if player.is_none() {
        state.player_before_show = None;
    }
    player
}

/// Clear the eager-show marker (window found in time or race lost).
pub(super) fn forget_the_player_awaiting_its_show() {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.player_before_show = None;
    }
}

/// Extended style the eager pass writes: ORs `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` onto `current`
/// and changes nothing else.
///
/// `WS_EX_NOACTIVATE`: read by the show itself — a window carrying it cannot take the foreground
/// when the player shows it (see `style_the_window_before_the_show`).
/// `WS_EX_TOOLWINDOW`: keeps a player's window out of the taskbar and Alt+Tab from the first frame
/// the Shell can list it; needed by a window with no film yet (warm resident started idle with
/// `--force-window=yes` would otherwise show a `No file` button; see `mpv_resident`). The ordinary
/// passes (`player_ex_style_for`, `pin_film_thumbnail::source_ex_style`) also add this bit and
/// never clear it.
///
/// What is NOT written here belongs to the road's ordinary passes: topmost band, press-through,
/// source invisibility (`player_ex_style_for`).
pub(super) fn eager_ex_style(current: isize) -> isize {
    current | WS_EX_NOACTIVATE.0 as isize | WS_EX_TOOLWINDOW.0 as isize
}

/// Ask for `pid`'s film window to be taken out of the Shell's lists from its first appearance.
///
/// WHY its own road: a hover/pin player is caught before its show by the eager pass or is the film
/// the user is about to see, so a hide+show after it is listed would blank a frame. The warm
/// resident is the opposite — a real top-level window parked off-display, 1x1, no film, nobody
/// watching (`mpv_resident::PARKED_AT`) — so the bit can be written and the show that makes the
/// Shell read it paid at any time; the earliest is the window's first appearance.
///
/// Starts and wakes the monitor rather than waiting on its clock: with no pid the monitor blocks on
/// `NOACTIVATE_WAKE`, and the window arrives about a quarter second after the player is begun. A
/// resident can be begun with no film behind it (its birth does not call `note_player_started`), so
/// this starts the monitor too (`ensure_noactivate_monitor`).
pub(super) fn note_a_window_to_unlist(pid: u32) {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.window_to_unlist = Some((pid, Instant::now()));
    }
    ensure_noactivate_monitor();
    wake_noactivate_monitor();
}

/// Test view: pid of the window awaiting unlist (`PlayerMonitorState::window_to_unlist`).
#[cfg(test)]
pub(super) fn the_window_to_unlist() -> Option<u32> {
    PLAYER_MONITOR
        .lock()
        .ok()
        .and_then(|state| state.window_to_unlist.map(|(pid, _)| pid))
}

/// Test helper: clear the unlist marker.
#[cfg(test)]
pub(super) fn forget_the_window_to_unlist() {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.window_to_unlist = None;
    }
}

/// Monitor wait/start cadence (ms) while an awaited window has not appeared: the start's cadence,
/// so the style bit is on the window before the player shows it (see `the_monitor_wait`,
/// `unlist_the_awaited_window`).
/// UNIT: ms; 5.
const A_WINDOW_COMING_MS: u64 = 5;

/// Take the awaited player's film window out of the Shell's lists.
/// CONTRACT: true = still waiting (window not found yet); false = no marker, marker older than
/// `PLAYER_BEFORE_THE_SHOW_WAIT` (cleared here), or window found and styled
/// (`give_a_players_window_no_button`, which clears the marker).
/// SAFETY: no caller precondition; window handles are obtained and checked internally.
unsafe fn unlist_the_awaited_window() -> bool {
    let Some((pid, begun)) = PLAYER_MONITOR
        .lock()
        .ok()
        .and_then(|state| state.window_to_unlist)
    else {
        return false;
    };
    if begun.elapsed() >= PLAYER_BEFORE_THE_SHOW_WAIT {
        if let Ok(mut state) = PLAYER_MONITOR.lock() {
            state.window_to_unlist = None;
        }
        return false;
    }

    !unsafe { give_a_players_window_no_button(pid) }
}

/// Window a player this app began has made for its film, found by the class its image wears
/// (`the_films_window_callback`); None for pid 0 or before the window exists.
///
/// A player's pipe can already be open before its window exists (see `mpv_resident::PIPE_UP_WAIT`).
///
/// SAFETY: returns a handle owned by another process; callers pass it only to Win32 style/size
/// calls (`SetWindowPos`, `SetWindowLongPtrW`, `ShowWindow`), and it may die at any time.
unsafe fn the_window_a_player_made(pid: u32) -> Option<HWND> {
    if pid == 0 {
        return None;
    }
    let mut data = TheFilmsWindowSearch {
        target_pid: pid,
        found: HWND::default(),
    };
    let _ = unsafe {
        EnumWindows(
            Some(the_films_window_callback),
            LPARAM(&mut data as *mut TheFilmsWindowSearch as isize),
        )
    };
    (!data.found.is_invalid()).then_some(data.found)
}

/// Put a player's own window at `box_` before it has a film in it: the warm resident's, sized to the
/// box its one placement will ask for so the player configures its output for that box rather than
/// growing after its first frame (see `pin_film_thumbnail::the_box_a_source_is_born_at`).
///
/// CONTRACT: dimensions clamped to >= 1 px; position unchanged (`SWP_NOMOVE`), no z-order or
/// activation change. Called from `mpv_resident::serve` when the born box is not
/// `mpv_resident::PARKED_SIZE`.
/// WHY synchronous `SetWindowPos` (not posted): must land before the file does — the file is handed
/// to the player down its pipe and a queued resize could be read only after the player opened the
/// film and configured its output for the old window (contrast
/// `pin_film_thumbnail::size_the_source`, which posts with `SWP_ASYNCWINDOWPOS`).
/// SAFETY: `pid` is a player this app began; only the size of its window is changed.
pub(super) unsafe fn size_a_players_window(pid: u32, box_: (i32, i32)) {
    let Some(window) = (unsafe { the_window_a_player_made(pid) }) else {
        return;
    };
    let (width, height) = (box_.0.max(1), box_.1.max(1));
    let _ = unsafe {
        SetWindowPos(
            window,
            None,
            0,
            0,
            width,
            height,
            SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE,
        )
    };
}

/// Put `eager_ex_style` bits on `pid`'s film window wherever it is in its life; false while the
/// window has not appeared yet, true once found and handled (clears `window_to_unlist`; see
/// `unlist_the_awaited_window`).
/// SAFETY: no caller precondition; the handle comes from `the_window_a_player_made(pid)`.
unsafe fn give_a_players_window_no_button(pid: u32) -> bool {
    let Some(window) = (unsafe { the_window_a_player_made(pid) }) else {
        return false;
    };

    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.window_to_unlist = None;
    }
    let current = unsafe { GetWindowLongPtrW(window, GWL_EXSTYLE) };
    let wanted = eager_ex_style(current);
    if wanted != current {
        let _ = unsafe { SetWindowLongPtrW(window, GWL_EXSTYLE, wanted) };
        // GOTCHA: a style written behind a window's back is not presented until the window re-reads
        // it — `SWP_FRAMECHANGED` (`pin_real_window::set_the_pin_window_appwindow`: same fact).
        let _ = unsafe {
            SetWindowPos(
                window,
                None,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            )
        };
        // GOTCHA: the Shell lists a window as it is shown, so an already-visible window keeps the
        // button it was listed with until shown again. This is the resident's window (parked
        // off-display, 1x1, no film, nobody watching): hide+show here beats a `No file` button left
        // until the first hover, or forever.
        if unsafe { IsWindowVisible(window) }.as_bool() {
            let _ = unsafe { ShowWindow(window, SW_HIDE) };
            let _ = unsafe { ShowWindow(window, SW_SHOWNOACTIVATE) };
        }
        note_pin_trace!("player window {:?} taken out of the Shell's lists", window);
    }
    true
}

/// What the eager before-show pass found of a player's film window (class-filtered, hidden allowed).
pub(super) enum BeforeTheShow {
    /// Window not found yet (player has not made it), or found hidden and styled with
    /// `eager_ex_style`; the pass keeps looking.
    NotYet,
    /// Window is visible and already wears `WS_EX_NOACTIVATE`: an earlier pass styled it before the
    /// show, so the show could not activate it.
    Styled,
    /// Window is visible without `WS_EX_NOACTIVATE`: shown before this app had it; the ordinary
    /// road (`apply_noactivate_to_hwnd`) is all that is left.
    ShownFirst,
}

/// Window class mpv draws a film in (`mpv`): tells the film's window from every other top-level
/// window a player makes.
///
/// GOTCHA (measured on mpv 0.41.0): ~20 ms into a launch mpv makes a hidden `mpv-smtc` window (media
/// keys); the film's `mpv` window comes ~250 ms later and is shown 15–25 ms after that. Styling the
/// helper with `WS_EX_NOACTIVATE` made the film window appear at ~500 ms and already visible,
/// losing the show the eager pass exists to beat; styling the film's own window left timings intact
/// and the shown window still carried the bit.
///
/// A build naming its window otherwise is not mis-styled: `style_the_window_before_the_show` finds
/// nothing and the ordinary road answers (`apply_noactivate_to_hwnd`).
const A_FILMS_WINDOW_CLASS: &str = "mpv";

/// Window class FFmpeg's player gives its film window (`SDL_app`, SDL2; never `mpv`).
///
/// GOTCHA: this is why every ffplay hover used to pay a frame the size of the film: the eager pass
/// searched `mpv` under an `ffplay.exe` pid, found nothing, and the ordinary pass (visible windows
/// only) saw the window only once on the glass — a 3840x2160 film stood at its own size for the
/// 350–410 ms launch+adoption took before the host covered it.
///
/// Measured (ffplay 9.0.2, SDL2): window exists hidden at 640x480 50–70 ms into the launch, styled
/// while hidden at 195–285 ms, shown by the player at 250–340 ms as 2560x1440. `STARTUPINFO`
/// `SW_HIDE` is ignored by it, so hiding must be this app's call (see
/// `style_the_window_before_the_show`).
const SDL_FILMS_WINDOW_CLASS: &str = "SDL_app";

/// Class a film's window wears for the player this app last began (`video_process_image()`): `mpv`
/// for mpv, `SDL_app` for FFmpeg's player; the two engines name it differently and a pass naming
/// the wrong one finds nothing (see `SDL_FILMS_WINDOW_CLASS`).
///
/// The image is written by `note_player_process` (called from `set_noactivate_for_process` via
/// `video_playback::note_player_started`) before the player's window exists, so the answer is the
/// player being begun. f3d viewers are found by their own thread and `vtkOpenGL` class
/// (`f3d_player`), not here.
fn a_films_window_class() -> &'static str {
    films_window_class_for(video_process_image())
}

/// Class a film's window wears for image name `image` alone (no shared state; testable; see
/// `a_films_window_class`).
/// CONTRACT: `FFPLAY_IMAGE_NAME` -> `SDL_FILMS_WINDOW_CLASS`; every other image ->
/// `A_FILMS_WINDOW_CLASS` (`mpv`).
/// WHY the `mpv` fallback: the class this pass searched before ffplay was on this road; another
/// image (e.g. `f3d.exe`) finds nothing here on purpose — a viewer's window is its own thread's.
fn films_window_class_for(image: &str) -> &'static str {
    if image == FFPLAY_IMAGE_NAME {
        SDL_FILMS_WINDOW_CLASS
    } else {
        A_FILMS_WINDOW_CLASS
    }
}

/// lParam payload for `the_films_window_callback`: target pid and the matching window found
/// (enumeration stops on match: the callback returns `FALSE`).
struct TheFilmsWindowSearch {
    target_pid: u32,
    found: HWND,
}

/// `EnumWindows` callback matching a window of `TheFilmsWindowSearch::target_pid` by class
/// (`films_window_class_for` of the pid's recorded image, else `a_films_window_class()`); unlike
/// `enum_windows_callback` it does not require visibility and skips owned windows.
/// GOTCHA: takes the first match (returns `FALSE` to stop enumeration); class compare is ASCII
/// case-insensitive.
/// SAFETY: `lparam` must be a valid `*mut TheFilmsWindowSearch` alive for the `EnumWindows` call.
unsafe extern "system" fn the_films_window_callback(
    hwnd: HWND,
    lparam: LPARAM,
) -> windows::Win32::Foundation::BOOL {
    let data = &mut *(lparam.0 as *mut TheFilmsWindowSearch);
    let mut window_pid: u32 = 0;
    GetWindowThreadProcessId(hwnd, Some(&mut window_pid));

    if window_pid != data.target_pid {
        return windows::Win32::Foundation::BOOL(1);
    }
    if let Ok(owner) = GetWindow(hwnd, GW_OWNER) {
        if !owner.is_invalid() {
            return windows::Win32::Foundation::BOOL(1);
        }
    }

    let mut class: [u16; 64] = [0; 64];
    let named = GetClassNameW(hwnd, &mut class);
    let class_name = match video_process_image_for(data.target_pid) {
        Some(image) => films_window_class_for(image),
        None => a_films_window_class(),
    };
    if named <= 0
        || !String::from_utf16_lossy(&class[..named as usize]).eq_ignore_ascii_case(class_name)
    {
        return windows::Win32::Foundation::BOOL(1);
    }

    data.found = hwnd;
    windows::Win32::Foundation::BOOL(0)
}

/// Style a player's film window (`eager_ex_style`) the moment it exists, before anyone shows it.
/// CONTRACT: `BeforeTheShow::NotYet` when no matching window exists yet or when it was found hidden
/// (now styled); `Styled` when visible with `WS_EX_NOACTIVATE` already set; `ShownFirst` when
/// visible without it. Visible windows are never restyled here.
/// SAFETY: no caller precondition; handles come from `EnumWindows` for `pid` and are passed only
/// to `GetWindowLongPtrW` / `SetWindowLongPtrW` / `IsWindowVisible`.
pub(super) unsafe fn style_the_window_before_the_show(pid: u32) -> BeforeTheShow {
    let mut data = TheFilmsWindowSearch {
        target_pid: pid,
        found: HWND::default(),
    };
    let _ = EnumWindows(
        Some(the_films_window_callback),
        LPARAM(&mut data as *mut TheFilmsWindowSearch as isize),
    );

    if data.found.is_invalid() {
        return BeforeTheShow::NotYet;
    }

    // GOTCHA: the race is read off the style the visible window wears, not a per-pass record: a
    // visible window carrying `WS_EX_NOACTIVATE` was styled by an earlier pass before its show; one
    // without was shown before this app had its handle (`BeforeTheShow::ShownFirst`).
    let current = GetWindowLongPtrW(data.found, GWL_EXSTYLE);
    if IsWindowVisible(data.found).as_bool() {
        return if current & WS_EX_NOACTIVATE.0 as isize != 0 {
            BeforeTheShow::Styled
        } else {
            BeforeTheShow::ShownFirst
        };
    }

    SetWindowLongPtrW(data.found, GWL_EXSTYLE, eager_ex_style(current));
    BeforeTheShow::NotYet
}

/// Wake event for the no-activate monitor; auto-reset, created lazily once per process.
/// Signalled through `wake_noactivate_monitor` (player launch / unlist requests).
/// GOTCHA: creation failure stores 0 (null handle); `wait_for_noactivate_wake` then sleeps
/// `timeout_ms.unwrap_or(NOACTIVATE_IDLE_WAIT_MS)` instead of waiting on null.
/// WHY `isize`: `HANDLE` wraps a raw pointer and is not `Sync` (`VIDEO_HWND` is stored the same
/// way); `noactivate_wake_handle` casts the number back.
pub(super) static NOACTIVATE_WAKE: Lazy<isize> = Lazy::new(|| {
    unsafe { CreateEventW(None, false, false, None) }
        .map(|handle| handle.0 as isize)
        .unwrap_or_default()
});

/// `NOACTIVATE_WAKE` as a `HANDLE`; null (0) when event creation failed.
pub(super) fn noactivate_wake_handle() -> HANDLE {
    HANDLE(*NOACTIVATE_WAKE as *mut core::ffi::c_void)
}

/// Wait on `NOACTIVATE_WAKE` for `timeout_ms`, or `None` for no timeout (maps to `u32::MAX`).
/// CONTRACT: a null handle sleeps `timeout_ms.unwrap_or(NOACTIVATE_IDLE_WAIT_MS)` instead; a failed
/// wait returns like a timeout.
pub(super) fn wait_for_noactivate_wake(timeout_ms: Option<u64>) {
    let handle = noactivate_wake_handle();
    if handle.0.is_null() {
        // GOTCHA: a null event handle makes WaitForSingleObject fail at once; sleep instead so a
        // monitor on a machine with no event neither spins nor misses `RUNNING` going false.
        std::thread::sleep(Duration::from_millis(
            timeout_ms.unwrap_or(NOACTIVATE_IDLE_WAIT_MS),
        ));
        return;
    }

    let timeout_ms = timeout_ms.map_or(u32::MAX, |ms| u32::try_from(ms).unwrap_or(u32::MAX));
    // A failed wait is treated as the timeout: the caller loops and looks at the player anyway.
    let _ = unsafe { WaitForSingleObject(handle, timeout_ms) };
}

/// Signal `NOACTIVATE_WAKE` so an idle monitor looks now (`set_noactivate_for_process`,
/// `note_a_window_to_unlist`); no-op if the event handle is null (`SetEvent` error ignored).
pub(super) fn wake_noactivate_monitor() {
    let _ = unsafe { SetEvent(noactivate_wake_handle()) };
}

pub(super) fn set_noactivate_for_process(pid: u32, image: &'static str) {
    note_player_process(pid, image);

    // 10 immediate tries before the player can create/show its window and steal focus;
    // `yield_now` lets the newly spawned player run between misses.
    unsafe {
        for _ in 0..10 {
            if try_apply_noactivate_style(pid) {
                // Found and styled; the monitor keeps re-asserting in case the window is recreated.
                break;
            }
            // Yield rather than busy-spin; the window appears on the player's first frames.
            std::thread::yield_now();
        }
    }

    ensure_noactivate_monitor();
    // WHY wake: an idle monitor blocks in `wait_for_noactivate_wake(None)` on this event (500 ms
    // sleep fallback when event creation failed); without SetEvent a new player's window waits for
    // the next timeout, or forever.
    wake_noactivate_monitor();
}

/// Build the `lParam` for a posted `WM_KEYDOWN`/`WM_KEYUP` from `scan`.
/// UNIT: bits 0..=15 repeat count = 1; bits 16..=23 scan code (US layout, Set 1; `0x19` for `P`);
/// bits 30..=31 zero, the same value posted for key-down and key-up.
/// GOTCHA: posting `lParam` 0 does NOT pause FFmpeg's player; the scan code is required. SDL maps a
/// Win32 key message virtual-key -> scan code -> key symbol; scan code 0 is no key symbol, so the
/// player cannot match `p`. mpv reads the same message the same way.
/// WHY bit 30 clear: SDL reads bit 30 as auto-repeat and drops repeats; a repeated pause key would
/// toggle twice, so a hand resting on the bar button would flicker instead of holding.
pub(super) fn ffplay_key_lparam(scan: u32) -> LPARAM {
    LPARAM((scan as isize) << 16 | 1)
}

/// Pause key for both engines: `(virtual-key code, scan code)`.
/// UNIT: VK `b'P'` (`0x50`); scan code `0x19` (US layout). Both read it as `p`: ffplay has `p`
/// compiled in as its pause key; mpv gets `video_launch::MPV_PAUSE_BINDING` (`p cycle pause`).
pub(super) const VIDEO_PAUSE_KEY: (u32, u32) = (b'P' as u32, 0x19);

/// The window of `pid`'s player if it has one up; `None` while it is starting (the window appears
/// after the player reads the file header) or when the published handle belongs to another pid.
///
/// CONTRACT: a hosted source returns `pin_film_thumbnail::the_source_window()`; otherwise
/// `VIDEO_HWND` is used only if `IsWindow` and its owning pid equals `pid`.
/// WHY pid check: a relaunch leaves two players alive (`retire_replaced_player`) and `VIDEO_HWND`
/// names whichever window the monitor found last; a key meant for the asking pid (e.g. the
/// replacement) would otherwise be posted to another pid's window (e.g. the retiring player's)
/// whenever `VIDEO_HWND` names that window.
/// GOTCHA: this read clears a dead `VIDEO_HWND`; a player whose window was torn down and went on
/// running must not keep receiving keys forever.
pub(super) fn video_window_for(pid: u32) -> Option<HWND> {
    if pid == 0 {
        return None;
    }

    // Hosted sources never publish `VIDEO_HWND` (see `try_apply_noactivate_style` hosted branch);
    // the player-made source window is the only handle the Shell thumbnail road has.
    if pin_film_thumbnail::the_source_is_up(pid) {
        return pin_film_thumbnail::the_source_window();
    }

    let hwnd_val = VIDEO_HWND.load(Ordering::SeqCst);
    if hwnd_val == 0 {
        return None;
    }

    // SAFETY: `hwnd_val` may be stale/reused; it is a raw handle value never dereferenced, only
    // passed to `IsWindow`/`GetWindowThreadProcessId`. `IsWindow` rejects a dead handle (cleared
    // here); a window destroyed before `PostMessageW` fails that call and the caller answers false.
    let hwnd = HWND(hwnd_val as *mut core::ffi::c_void);
    unsafe {
        if !IsWindow(hwnd).as_bool() {
            VIDEO_HWND.store(0, Ordering::SeqCst);
            return None;
        }

        let mut owner: u32 = 0;
        GetWindowThreadProcessId(hwnd, Some(&mut owner));
        (owner == pid).then_some(hwnd)
    }
}

/// Whether a held player was begun at a level the pin has since moved off, so a pause key must
/// not be posted to it.
///
/// CONTRACT: `held && !hold_owed && playing_at != level`.
/// WHY: a held FFmpeg player's level is left owed to the next player rather than written to its
/// mixer session (`pin_chrome_layout::pin_level_settled_by` -> `PinLevelSettling::OwedToTheNextPlayer`);
/// releasing the hold by key would resume it at the old level while the bar shows the new one.
/// `video_key_pause` returns false and `toggle_pinned_playback` falls back to
/// `pin_playback::restart_pinned_player` at the held second (0 if finished) with the pin's level.
/// The two allowed cases differ:
/// - `held == false`: the press is stopping a playing film; refusing would end its player
///   (`pin_playback::hold_pinned_player_without_a_key`), the last-resort hold.
/// - `hold_owed == true`: a relaunch hold has not reached the player yet; the key is what
///   `video_retire::settle_pending_hold` delivers, and a level change does not cancel it.
pub(super) fn level_is_owed_to_the_next_player(
    held: bool,
    hold_owed: bool,
    playing_at: u32,
    level: u32,
) -> bool {
    held && !hold_owed && playing_at != level
}

/// `level_is_owed_to_the_next_player` applied to the current pin's transport/volume
/// (`paused_at.is_some()`, `pending_hold`, `playing_at`, `level`); false when unpinned.
pub(super) fn pinned_level_is_owed_to_the_next_player() -> bool {
    pinned_playback_state().is_some_and(|(_, _, transport, volume)| {
        level_is_owed_to_the_next_player(
            transport.paused_at.is_some(),
            transport.pending_hold,
            volume.playing_at,
            volume.level,
        )
    })
}

/// Test-only count of pause-key posts committed to (`video_key_pause_for`), taken before the window
/// lookup; a missing/failed window still counts. Test players are ids no process holds by default
/// (`video_playback::spawn_player` -> `PlayerProcess::Noted`), so `video_window_for` returns `None`
/// and `PostMessageW` never runs; transport state alone cannot distinguish a told player from an
/// untold one. The release binary carries none of this.
#[cfg(test)]
static PAUSE_POSTS: AtomicU64 = AtomicU64::new(0);

/// Pause-key posts counted so far; test-only (see `PAUSE_POSTS`).
#[cfg(test)]
pub(super) fn pause_posts() -> u64 {
    PAUSE_POSTS.load(Ordering::Acquire)
}

/// Reset `PAUSE_POSTS` to 0 so each test counts its own.
#[cfg(test)]
pub(super) fn clear_pause_posts() {
    PAUSE_POSTS.store(0, Ordering::SeqCst);
}

/// Post the pause key to the current player's window (`video_key_pause_for(VIDEO_PID)`), answering
/// whether both key messages were queued.
///
/// It is one key path for both engines: ffplay reads a posted `P` as `p`, and mpv is launched with
/// `video_launch::MPV_PAUSE_BINDING` (`p cycle pause`) (see `VIDEO_PAUSE_KEY`).
/// FFmpeg's player reports no state; `PinTransport` keeps what this app asserted (`transport_playing`
/// gates on observed process liveness). The window comes from `video_window_for` (`VIDEO_HWND`, or
/// `pin_film_thumbnail::the_source_window` for a hosted source).
/// REFUSAL: returns false when `pinned_level_is_owed_to_the_next_player()` (held player at an old
/// level cannot be resumed by key; `toggle_pinned_playback` restarts it instead). A pending hold
/// (`hold_owed`) is not refused: the key is what delivers it (`video_retire::settle_pending_hold`).
pub(super) fn video_key_pause() -> bool {
    if pinned_level_is_owed_to_the_next_player() {
        return false;
    }

    video_key_pause_for(VIDEO_PID.load(Ordering::SeqCst))
}

/// Post `VIDEO_PAUSE_KEY` down then up to `pid`'s window via `video_window_for`; true only if both
/// `PostMessageW` calls succeed (queued, not proof the player read them). Sole caller:
/// `video_key_pause`.
/// GOTCHA: the key toggles; the caller owns direction (a held player is a still frame; posting
/// again plays it).
/// Window extended styles (`WS_EX_TRANSPARENT`, `WS_EX_NOACTIVATE`, `WS_EX_LAYERED`) do not stop a
/// posted key from reaching the window.
pub(super) fn video_key_pause_for(pid: u32) -> bool {
    // Counted before the window lookup: test players have no window (`PAUSE_POSTS`), and the
    // count records the app committing to tell the player, not proof it landed.
    #[cfg(test)]
    PAUSE_POSTS.fetch_add(1, Ordering::Relaxed);

    let Some(hwnd) = video_window_for(pid) else {
        return false;
    };

    // SAFETY: `hwnd` came from `video_window_for` (live window owned by `pid`), but it may be
    // destroyed before the posts; `PostMessageW` on a dead window fails (`Err`) and returns false.
    // No memory is dereferenced; delivery to the player is not guaranteed.
    unsafe {
        let (vk, scan) = VIDEO_PAUSE_KEY;
        let lparam = ffplay_key_lparam(scan);
        // The release is as required as the press: a down without its up leaves the key stuck in the
        // player's key state, so the next pause press is not reported until an up arrives.
        let down = PostMessageW(hwnd, WM_KEYDOWN, WPARAM(vk as usize), lparam).is_ok();
        let up = PostMessageW(hwnd, WM_KEYUP, WPARAM(vk as usize), lparam).is_ok();
        down && up
    }
}

/// Whether `CURRENT_MEDIA.video_process` (FFmpeg's player, video or audio) is still running. On
/// exit clears `media.video_process`, `VIDEO_HWND`/`VIDEO_PID` (only if `VIDEO_PID` CAS matches),
/// the per-pid player image and the `engine_processes` record, then refreshes
/// `A_PLAYER_MAY_BE_RUNNING` outside the media lock.
pub(super) fn is_video_process_running() -> bool {
    let mut confirmed_gone = false;
    let running = is_video_process_running_inner(&mut confirmed_gone);
    if confirmed_gone {
        refresh_a_player_may_be_running();
    }
    running
}

/// Body of `is_video_process_running`; `confirmed_gone` is set only when `try_wait` reported exit
/// and state was cleared (caller refreshes `A_PLAYER_MAY_BE_RUNNING` outside the media lock).
fn is_video_process_running_inner(confirmed_gone: &mut bool) -> bool {
    if let Ok(mut media_guard) = CURRENT_MEDIA.lock() {
        if let Some(ref mut media) = *media_guard {
            if let Some(ref mut process) = media.video_process {
                match process.try_wait() {
                    Ok(Some(_)) => {
                        let pid = process.id();
                        media.video_process = None;
                        if VIDEO_PID
                            .compare_exchange(pid, 0, Ordering::SeqCst, Ordering::SeqCst)
                            .is_ok()
                        {
                            VIDEO_HWND.store(0, Ordering::SeqCst);
                        }
                        clear_player_image(pid);
                        // Confirmed gone: drop its engine-process record (owned entry + state file)
                        // so startup `reap_leftovers` does not chase a dead pid.
                        engine_processes::forget(pid);
                        *confirmed_gone = true;
                        return false;
                    }
                    Ok(None) => return true,
                    Err(_) => {
                        media.video_process = None;
                        VIDEO_HWND.store(0, Ordering::SeqCst);
                        // Keep VIDEO_PID and its player image: try_wait errored (not confirmed
                        // dead), so leftover-process sweeps can still verify and end it.
                        return false;
                    }
                }
            }
        }
    }
    false
}

/// Whether process `handle`'s executable file name equals `expected_name`, ASCII case-insensitive.
/// CONTRACT: false if `QueryFullProcessImageNameW` fails; only the file name is compared, not the
/// directory.
/// SAFETY: `handle` must be a live process handle opened with `PROCESS_QUERY_LIMITED_INFORMATION`.
pub(super) unsafe fn process_image_matches(handle: HANDLE, expected_name: &str) -> bool {
    let mut buffer = [0u16; 1024];
    let mut len = buffer.len() as u32;
    if QueryFullProcessImageNameW(
        handle,
        PROCESS_NAME_WIN32,
        PWSTR(buffer.as_mut_ptr()),
        &mut len,
    )
    .is_err()
    {
        return false;
    }

    let path = String::from_utf16_lossy(&buffer[..len as usize]);
    std::path::Path::new(&path)
        .file_name()
        .is_some_and(|name| name.eq_ignore_ascii_case(std::ffi::OsStr::new(expected_name)))
}

/// True when `pid` is alive and its executable name matches the image noted for `pid`
/// (`video_process_image_for`); false for a pid this run did not note or when `OpenProcess` or the
/// image query fails.
pub(super) fn is_player_pid_alive(pid: u32) -> bool {
    let Some(expected) = video_process_image_for(pid) else {
        return false;
    };
    unsafe {
        let Ok(handle) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
            return false;
        };
        let matches = process_image_matches(handle, expected);
        let _ = CloseHandle(handle);
        matches
    }
}

/// Suspend every thread of the player being replaced (the hold for an engine with no command
/// channel), returning the count suspended. `PLAYER_MONITOR.suspended_players` holds `(pid, threads)`
/// for each so `terminate_player_pid` can resume a player whose kill request was refused.
///
/// WHY: FFmpeg's player is told nothing once running; the pause key is a toggle the pin's own
/// transport uses. Suspended threads draw/present nothing, so the last frame stays. It is the hold
/// a hover gets for the pin that takes it up (`pin_playback::freeze_the_outgoing_picture`).
/// CONTRACT: 0 for `pid == 0` or when the snapshot finds no thread; a pid already in
/// `suspended_players` returns its recorded count without suspending again (a second suspension
/// would need a second `ResumeThread`; see `resume_suspended_player`).
/// ORDER: a handful of `OpenThread`/`SuspendThread` calls once per relaunch, never on a gesture.
pub(super) fn suspend_player_threads(pid: u32) -> usize {
    if pid == 0 {
        return 0;
    }

    if let Ok(state) = PLAYER_MONITOR.lock() {
        if let Some((_, threads)) = state
            .suspended_players
            .iter()
            .find(|(suspended, _)| *suspended == pid)
        {
            return *threads;
        }
    }

    let threads = suspend_the_threads(pid);
    if threads > 0 {
        if let Ok(mut state) = PLAYER_MONITOR.lock() {
            state.suspended_players.push((pid, threads));
        }
    }
    threads
}

/// Resume the threads recorded for `pid` and forget the record, returning the recorded count (0 if
/// none). Production caller: `terminate_player_pid`, when its kill request failed/was refused and
/// `pid` is still alive; normally a frozen player is ended, never resumed.
/// WHY: a refused kill must not leave a process suspended forever behind a window nothing owns.
/// Test stand-in: `SUSPEND_STAND_IN` `Some(_)` skips `resume_the_threads`.
pub(super) fn resume_suspended_player(pid: u32) -> usize {
    let threads = {
        let Ok(mut state) = PLAYER_MONITOR.lock() else {
            return 0;
        };
        let Some(at) = state
            .suspended_players
            .iter()
            .position(|(suspended, _)| *suspended == pid)
        else {
            return 0;
        };
        state.suspended_players.remove(at).1
    };

    #[cfg(test)]
    if SUSPEND_STAND_IN.lock().is_ok_and(|held| held.is_some()) {
        return threads;
    }

    resume_the_threads(pid);
    threads
}

/// Drop `pid` from `PLAYER_MONITOR.suspended_players`. Called by `terminate_player_pid` after the
/// kill request either way; WHY: the record claims a live process and PIDs are reused.
pub(super) fn forget_suspended_player(pid: u32) {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state
            .suspended_players
            .retain(|(suspended, _)| *suspended != pid);
    }
}

/// Test view of `suspended_players`: pids this app suspended and has not ended/forgotten, so a run
/// can assert the on-screen player was the one frozen and its replacement was not.
#[cfg(test)]
pub(super) fn suspended_players() -> Vec<u32> {
    PLAYER_MONITOR
        .lock()
        .map(|state| {
            state
                .suspended_players
                .iter()
                .map(|(pid, _)| *pid)
                .collect()
        })
        .unwrap_or_default()
}

/// Clear `PLAYER_MONITOR.suspended_players` so each test starts empty.
#[cfg(test)]
pub(super) fn clear_suspended_players() {
    if let Ok(mut state) = PLAYER_MONITOR.lock() {
        state.suspended_players.clear();
    }
}

/// Suspend every thread of `pid` found by a `TH32CS_SNAPTHREAD` snapshot; returns the count actually
/// suspended. Under `cfg(test)` returns `*SUSPEND_STAND_IN` when `Some` without touching the machine.
fn suspend_the_threads(pid: u32) -> usize {
    #[cfg(test)]
    if let Some(threads) = SUSPEND_STAND_IN.lock().ok().and_then(|held| *held) {
        return threads;
    }
    // SAFETY: the snapshot is created and closed here; each thread handle is opened with
    // THREAD_SUSPEND_RESUME and closed immediately after `SuspendThread`.
    unsafe {
        let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPTHREAD, 0) else {
            return 0;
        };
        let mut entry = THREADENTRY32 {
            dwSize: std::mem::size_of::<THREADENTRY32>() as u32,
            ..Default::default()
        };
        let mut suspended = 0;
        if Thread32First(snapshot, &mut entry).is_ok() {
            loop {
                if entry.th32OwnerProcessID == pid {
                    if let Ok(thread) = OpenThread(THREAD_SUSPEND_RESUME, false, entry.th32ThreadID)
                    {
                        if SuspendThread(thread) != u32::MAX {
                            suspended += 1;
                        }
                        let _ = CloseHandle(thread);
                    }
                }
                if Thread32Next(snapshot, &mut entry).is_err() {
                    break;
                }
            }
        }
        let _ = CloseHandle(snapshot);
        suspended
    }
}

/// Resume every thread of `pid` named by a `TH32CS_SNAPTHREAD` snapshot; a thread that ended before
/// `OpenThread` is skipped (open failure is not an error). Production reaches it via
/// `resume_suspended_player`; tests call it directly.
fn resume_the_threads(pid: u32) {
    // SAFETY: the snapshot is created and closed here; each thread handle is opened with
    // THREAD_SUSPEND_RESUME and closed after `ResumeThread`.
    unsafe {
        let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPTHREAD, 0) else {
            return;
        };
        let mut entry = THREADENTRY32 {
            dwSize: std::mem::size_of::<THREADENTRY32>() as u32,
            ..Default::default()
        };
        if Thread32First(snapshot, &mut entry).is_ok() {
            loop {
                if entry.th32OwnerProcessID == pid {
                    if let Ok(thread) = OpenThread(THREAD_SUSPEND_RESUME, false, entry.th32ThreadID)
                    {
                        let _ = ResumeThread(thread);
                        let _ = CloseHandle(thread);
                    }
                }
                if Thread32Next(snapshot, &mut entry).is_err() {
                    break;
                }
            }
        }
        let _ = CloseHandle(snapshot);
    }
}

/// Test stand-in for how many threads a suspension suspends; default `Some(1)` and never cleared
/// in-tree, so every `cfg(test)` call to `suspend_the_threads`/`resume_suspended_player` takes this
/// answer instead of calling `SuspendThread`/`ResumeThread`.
/// GOTCHA: `a_suspended_process_can_still_be_ended` and
/// `a_suspended_process_runs_again_once_it_is_resumed` therefore never suspend their real child.
#[cfg(test)]
static SUSPEND_STAND_IN: Mutex<Option<usize>> = Mutex::new(Some(1));

/// Terminate `pid` if it is still the player this app began: image-checked against
/// `video_process_image_for(pid)`, non-blocking (requests termination, never waits for exit).
///
/// CONTRACT: no-op for `pid == 0`; never ends `std::process::id()`; requests termination only when
/// the image matches; always `forget_suspended_player(pid)`; if the request failed/was refused and
/// `pid` is still alive, resumes a suspended player so it is not left frozen.
/// XREF: `video_retire::note_an_end_while_standing(pid)` runs first for every non-zero player end;
/// an end before its replacement stands is the black-band case the relaunch order avoids.
/// GOTCHA: `TerminateProcess` ends a suspended process too, so suspension does not block ending.
pub(super) fn terminate_player_pid(pid: u32) {
    if pid == 0 {
        return;
    }

    note_an_end_while_standing(pid);
    // SAFETY: the handle is opened with PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION for
    // the image check and `TerminateProcess`, and closed in this block. Image match prevents killing
    // a reused pid; `pid == std::process::id()` is never ended, though bookkeeping still runs for it.
    let expected = video_process_image_for(pid);
    let requested = pid != std::process::id()
        && expected.is_some_and(|expected| unsafe {
            OpenProcess(
                PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION,
                false,
                pid,
            )
            .is_ok_and(|handle| {
                let requested =
                    process_image_matches(handle, expected) && TerminateProcess(handle, 1).is_ok();
                let _ = CloseHandle(handle);
                requested
            })
        });

    if !requested && is_player_pid_alive(pid) && resume_suspended_player(pid) > 0 {
        note_pin_trace!("suspended player could not be ended pid {pid}: let go of");
    }
    forget_suspended_player(pid);
}

/// Clear the video-process state for `pid` once it is confirmed gone.
/// CONTRACT: always drops `pid` from `player_images`; only when the `VIDEO_PID` CAS `pid -> 0`
/// succeeds does it clear `VIDEO_HWND`, forget `pid`'s `engine_processes` record and take down the
/// hover host it held; always refreshes `A_PLAYER_MAY_BE_RUNNING`.
pub(super) fn clear_video_process_state(pid: u32) {
    clear_player_image(pid);
    if VIDEO_PID
        .compare_exchange(pid, 0, Ordering::SeqCst, Ordering::SeqCst)
        .is_ok()
    {
        VIDEO_HWND.store(0, Ordering::SeqCst);
        // A hover host has no owner without its player: take it down rather than leave a black
        // top-level rectangle, only if it held `pid`
        // (`hover_film_host::take_down_the_hover_film_host_if_it_held`).
        unsafe { hover_film_host::take_down_the_hover_film_host_if_it_held(pid) };
        // Confirmed gone: forget its engine-process record so startup `reap_leftovers` does not
        // chase a dead pid (`src/app/engine_processes.rs::forget`).
        engine_processes::forget(pid);
    }
    refresh_a_player_may_be_running();
}

/// Kill the player named by `VIDEO_PID` when it is still alive, whichever engine it is; clears state
/// only once `is_player_pid_alive(pid)` is false.
///
/// CONTRACT: `pid == 0` only refreshes `A_PLAYER_MAY_BE_RUNNING`; skips the mpv resident
/// (`mpv_resident::holds_the_pid`) and a warm model (`hover_film_host::the_warm_model_is`); a dead
/// pid clears state; a live one goes to `terminate_player_pid` and is cleared if then dead.
/// WHY: a player can outlive its `Child` handle (failed kill or dropped handle); without the sweep a
/// survivor keeps its window and the next hover stacks a second player. The image noted for the pid
/// (`note_player_process`) makes `terminate_player_pid` end an mpv stray as mpv, never as ffplay.
pub fn kill_stray_video_process() {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid == 0 {
        refresh_a_player_may_be_running();
        return;
    }

    // Resident is kept between hovers on purpose; sweeps are for players outliving their hover
    // (`mpv_resident::holds_the_pid`).
    if mpv_resident::holds_the_pid(pid) {
        return;
    }

    // Warm model is the same kind of kept player for a viewer: its TTL is `Engine → F3D TTL`
    // (`config.f3d_idle`), not this sweep, which runs while nothing is hovered — exactly when a kept
    // model stands (`hover_film_host::the_warm_model_is`).
    if hover_film_host::the_warm_model_is(pid) {
        return;
    }

    if !is_player_pid_alive(pid) {
        clear_video_process_state(pid);
        return;
    }

    terminate_player_pid(pid);

    if !is_player_pid_alive(pid) {
        clear_video_process_state(pid);
    }
}

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;

    /// `the_monitor_wait` cadence: 5 ms while `elapsed < 250 ms` or `launching` (start cadence), 20 ms
    /// under 2 s, else 100 ms; the `VIDEO_START_WAIT_SECS` bound on `launching` is set by the caller
    /// (`ensure_noactivate_monitor`).
    #[test]
    fn a_pending_relaunch_is_looked_for_at_the_starts_cadence() {
        assert_eq!(
            the_monitor_wait(Duration::from_millis(10), false),
            5,
            "a player that has just been begun"
        );
        assert_eq!(
            the_monitor_wait(Duration::from_secs(30), true),
            5,
            "a replacement waiting for its window, however long the pin has been up"
        );
        assert_eq!(
            the_monitor_wait(Duration::from_secs(1), true),
            5,
            "and the same inside the first two seconds"
        );
        assert_eq!(
            the_monitor_wait(Duration::from_secs(1), false),
            20,
            "a young player is watched closer than the idle cadence"
        );
        assert_eq!(
            the_monitor_wait(Duration::from_secs(30), false),
            100,
            "and nothing pending is the idle cadence the monitor always had"
        );
    }

    /// Eager-style marker: both hover and pin launches write it, and `a_player_awaits_its_show` yields
    /// `(pid, for_a_hover)` while `now - begun < PLAYER_BEFORE_THE_SHOW_WAIT` (strict); `None` when no
    /// marker was written or the wait has elapsed.
    #[test]
    fn the_eager_style_is_asked_for_both_roads_and_only_until_the_window_arrives() {
        let begun = Instant::now();
        assert_eq!(
            a_player_awaits_its_show(Some((42, begun, true)), begun),
            Some((42, true)),
            "a hover that has just begun its player is the one the pass runs for"
        );
        assert_eq!(
            a_player_awaits_its_show(Some((42, begun, false)), begun),
            Some((42, false)),
            "and so is a pin's, which is the window a launch must not activate either"
        );
        assert_eq!(
            a_player_awaits_its_show(None, begun),
            None,
            "a launch that noted nothing has no player to style before its show"
        );
        assert_eq!(
            a_player_awaits_its_show(Some((42, begun, true)), begun + PLAYER_BEFORE_THE_SHOW_WAIT),
            None,
            "and a player whose window never came is not looked for past its wait"
        );
    }

    /// `eager_ex_style` ORs `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` and leaves all other bits as-is.
    /// `WS_EX_TOOLWINDOW` keeps a player's window out of the Shell taskbar and Alt+Tab; ordinary end
    /// states add it too: `player_ex_style_for` (non-hosted hover/pin path) and
    /// `pin_film_thumbnail::source_ex_style` (hosted source; its test
    /// `the_invisible_knob_is_on_unless_it_says_zero_and_is_the_layered_bit`).
    #[test]
    fn the_eager_style_takes_the_window_out_of_the_taskbar_and_off_the_focus() {
        let noactivate = WS_EX_NOACTIVATE.0 as isize;
        let toolwindow = WS_EX_TOOLWINDOW.0 as isize;
        let inert = WS_EX_TOPMOST.0 as isize | WS_EX_TRANSPARENT.0 as isize;

        assert_eq!(
            eager_ex_style(0),
            noactivate | toolwindow,
            "a bare window is given the two bits a player's window must not be shown without"
        );
        assert_eq!(
            eager_ex_style(toolwindow),
            toolwindow | noactivate,
            "and a bit the player already wears is left exactly as it was"
        );
        assert_eq!(
            eager_ex_style(inert),
            inert | noactivate | toolwindow,
            "while the band, the press-through and the invisibility of a source stay the passes' own"
        );
    }

    /// End styles satisfy `eager_ex_style(styled) == styled`: `player_ex_style_for` from both
    /// `WS_EX_APPWINDOW` and `WS_EX_APPWINDOW | WS_EX_TOOLWINDOW` ends with `WS_EX_TOOLWINDOW` and
    /// `WS_EX_NOACTIVATE`, so the eager pass adds nothing the ordinary passes would undo. The hosted
    /// source's end state is `pin_film_thumbnail::source_ex_style`; neither road clears toolwindow.
    #[test]
    fn a_players_end_style_still_has_the_bit_the_eager_pass_writes() {
        let toolwindow = WS_EX_TOOLWINDOW.0 as isize;
        let noactivate = WS_EX_NOACTIVATE.0 as isize;

        // Two ends the ordinary passes are asked about: a fresh app window, and one already wearing
        // the toolwindow bit.
        let app_window = windows::Win32::UI::WindowsAndMessaging::WS_EX_APPWINDOW.0 as isize;
        for current in [app_window, app_window | toolwindow] {
            let styled = player_ex_style_for(current);
            assert_ne!(
                styled & toolwindow,
                0,
                "a player's window is out of the taskbar when the passes are done with it"
            );
            assert_ne!(styled & noactivate, 0, "and it never takes the keyboard");
            assert_eq!(
                eager_ex_style(styled),
                styled,
                "so the eager pass asks for nothing the end state does not already have: {styled:x}"
            );
        }
    }

    /// `films_window_class_for` picks `SDL_app` for `ffplay.exe`, `mpv` for `mpv.exe`, and defaults to
    /// `mpv` for any other image (e.g. `f3d.exe`: a viewer is found by its own thread/class).
    /// WHY: searching `mpv` under an ffplay pid found nothing, and `enum_windows_callback` ignores
    /// unshown windows, so a 4K ffplay hover stayed a 4K window on glass (see `SDL_FILMS_WINDOW_CLASS`).
    #[test]
    fn the_eager_pass_searches_for_the_class_the_player_it_began_names_its_window_with() {
        assert_eq!(
            films_window_class_for(FFPLAY_IMAGE_NAME),
            "SDL_app",
            "FFmpeg's player names its film's window with SDL's own class"
        );
        assert_eq!(
            films_window_class_for(MPV_IMAGE_NAME),
            "mpv",
            "and mpv names its own `mpv`, which is the class this pass has always searched for"
        );
        assert_eq!(
            films_window_class_for("f3d.exe"),
            "mpv",
            "a viewer is found by its own thread and its own class, so a third name is no name of a              film's window here and the pass is answered with the one it always had"
        );
    }

    /// A pid with no window returns `BeforeTheShow::NotYet`: the monitor keeps looking rather than
    /// treating it as a lost race (see `style_the_window_before_the_show`).
    #[test]
    fn a_hover_with_no_window_yet_is_awaited_rather_than_styled() {
        // Takes the suite lock (`pin_window::PIN_TESTS_ONE_AT_A_TIME`) because this enumerates
        // desktop windows, however hopeless the queried pid (see `tests::the_room_to_itself`).
        let _room = the_room_to_itself();
        assert!(
            matches!(
                unsafe { style_the_window_before_the_show(u32::MAX - 7) },
                BeforeTheShow::NotYet
            ),
            "a process that has made no window is no window to style yet"
        );
    }

    /// Make `MPV_IMAGE_NAME` the player image this process searches for and return the previous one;
    /// callers restore it with `note_player_process(VIDEO_PID, was)` because `PLAYER_MONITOR.process_image`
    /// is process-global (hold `tests::the_room_to_itself` / `pin_window::PIN_TESTS_ONE_AT_A_TIME`).
    /// The test window's class must match the searched class (`a_films_window_class` ->
    /// `films_window_class_for`) or enumeration finds nothing.
    fn stand_mpv_as_the_player() -> &'static str {
        let was = video_process_image();
        note_player_process(VIDEO_PID.load(Ordering::SeqCst), MPV_IMAGE_NAME);
        was
    }

    /// Create a top-level `WS_POPUP` window of this process with class `mpv`, 320x180 at
    /// `(-32000, -32000)`, optionally shown with `SW_SHOWNOACTIVATE`; the caller must destroy it.
    /// WHY class `mpv`: `stand_mpv_as_the_player` makes the eager pass search `mpv`; ffplay's
    /// `SDL_app` class is the same window under the other name (see `SDL_FILMS_WINDOW_CLASS`), and the
    /// pick is tested above by `the_eager_pass_searches_for_the_class_the_player_it_began_names_its_window_with`.
    /// Safety: the returned window is the caller's to destroy (`DestroyWindow`); the class remains
    /// registered for the process (see the `RegisterClassW` note in the body).
    unsafe fn a_film_window_of_the_tests_own(shown: bool) -> HWND {
        use windows::Win32::UI::WindowsAndMessaging::{
            CreateWindowExW, DefWindowProcW, RegisterClassW, WINDOW_EX_STYLE, WNDCLASSW, WS_POPUP,
        };

        unsafe extern "system" fn an_empty_window(
            hwnd: HWND,
            msg: u32,
            wparam: windows::Win32::Foundation::WPARAM,
            lparam: windows::Win32::Foundation::LPARAM,
        ) -> windows::Win32::Foundation::LRESULT {
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }

        unsafe {
            let instance = GetModuleHandleW(None).expect("this module");
            let class = w!("mpv");
            let wc = WNDCLASSW {
                lpfnWndProc: Some(an_empty_window),
                hInstance: instance.into(),
                lpszClassName: class,
                ..Default::default()
            };
            // A class registered by an earlier test is the same class; ignoring the duplicate error
            // keeps re-runs in one process working.
            let _ = RegisterClassW(&wc);

            let hwnd = CreateWindowExW(
                WINDOW_EX_STYLE::default(),
                class,
                w!(""),
                WS_POPUP,
                -32000,
                -32000,
                320,
                180,
                None,
                None,
                instance,
                None,
            )
            .expect("a film's window, off the desktop");
            if shown {
                let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
            }
            hwnd
        }
    }

    /// Eager pass styles an unshown film window on its first call (`NotYet`) with `WS_EX_NOACTIVATE |
    /// WS_EX_TOOLWINDOW`, and after `ShowWindow` returns `Styled` because the bits preceded the show
    /// (see `style_the_window_before_the_show`, `A_FILMS_WINDOW_CLASS`).
    #[test]
    fn the_eager_pass_styles_a_film_window_that_is_not_shown_yet() {
        // The window is this process's own with the player's class, so both desktop enumerations
        // (visible-only and eager class-filtered) could match it; hold the suite lock
        // (`pin_window::PIN_TESTS_ONE_AT_A_TIME`) so no other test's window is present.
        let _room = the_room_to_itself();
        use windows::Win32::UI::WindowsAndMessaging::DestroyWindow;

        unsafe {
            let was = stand_mpv_as_the_player();
            let hwnd = a_film_window_of_the_tests_own(false);
            let noactivate = WS_EX_NOACTIVATE.0 as isize;
            let toolwindow = WS_EX_TOOLWINDOW.0 as isize;

            assert!(
                matches!(
                    style_the_window_before_the_show(GetCurrentProcessId()),
                    BeforeTheShow::NotYet
                ),
                "a window nobody has shown is styled and the pass goes on looking"
            );
            let ex = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
            assert_ne!(ex & noactivate, 0, "and it is given `WS_EX_NOACTIVATE`");
            assert_ne!(
                ex & toolwindow,
                0,
                "with the bit that keeps it out of the Shell's taskbar from its first appearance"
            );

            let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
            assert!(
                matches!(
                    style_the_window_before_the_show(GetCurrentProcessId()),
                    BeforeTheShow::Styled
                ),
                "and the show it is now in is one the bits were already on the window for"
            );

            let _ = DestroyWindow(hwnd);
            note_player_process(VIDEO_PID.load(Ordering::SeqCst), was);
        }
    }

    /// The unlist road styles `WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE` before the Shell lists a window
    /// (warm resident: launched idle with `--force-window` and no file, would show a `No file` taskbar
    /// button; see `note_a_window_to_unlist`, `mpv_resident`). Runs both `shown_first` states: an
    /// unshown window just gets the bits; an already-listed window is hidden and shown again
    /// (`SW_SHOWNOACTIVATE`) because the Shell reads toolwindow on show. Cheap only because the resident
    /// window is parked off-display with no content.
    #[test]
    fn a_players_window_is_taken_out_of_the_shells_lists_from_its_first_appearance() {
        let _room = the_room_to_itself();
        use windows::Win32::UI::WindowsAndMessaging::DestroyWindow;

        let pid = unsafe { GetCurrentProcessId() };
        let the_bits = |hwnd: HWND| {
            let ex = unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) };
            (
                ex & (WS_EX_TOOLWINDOW.0 as isize) != 0,
                ex & (WS_EX_NOACTIVATE.0 as isize) != 0,
            )
        };

        let was = stand_mpv_as_the_player();
        for shown_first in [false, true] {
            forget_the_window_to_unlist();
            let window = unsafe { a_film_window_of_the_tests_own(shown_first) };
            let was_up = unsafe { IsWindowVisible(window) }.as_bool();
            assert_eq!(
                the_bits(window),
                (false, false),
                "a window as a player opens it is listed and may be activated"
            );

            note_a_window_to_unlist(pid);
            // Call the pass directly: `ensure_noactivate_monitor` returns immediately under
            // `cfg!(test)`, so no monitor thread consumes the marker. `false` means the window was
            // found, styled and removed from `window_to_unlist`.
            assert!(
                !unsafe { unlist_the_awaited_window() },
                "the window is there to be taken out of the lists, so nothing is left waiting for it"
            );
            assert_eq!(
                the_bits(window),
                (true, true),
                "so it wears the bits that keep it out of the taskbar and off the focus ({shown_first})"
            );
            assert_eq!(
                unsafe { IsWindowVisible(window) }.as_bool(),
                was_up,
                "and a window that was on the screen is left on the screen by the show the Shell                  read the bits with, where one caught before its show is left for the player to show"
            );
            assert_eq!(
                the_window_to_unlist(),
                None,
                "the marker is spent, so the monitor goes back to its own cadence"
            );

            let _ = unsafe { DestroyWindow(window) };
        }
        forget_the_window_to_unlist();
        note_player_process(VIDEO_PID.load(Ordering::SeqCst), was);
    }

    /// Spawn `cmd /c ping -n 30 127.0.0.1` (~30 s) with stdio nulled and `CREATE_NO_WINDOW`
    /// (`0x08000000`) so no console appears; callers kill + wait it.
    #[allow(clippy::zombie_processes)]
    fn a_process_to_suspend() -> std::process::Child {
        use std::os::windows::process::CommandExt;
        std::process::Command::new("cmd")
            .args(["/c", "ping", "-n", "30", "127.0.0.1"])
            .stdin(std::process::Stdio::null())
            .stdout(std::process::Stdio::null())
            .stderr(std::process::Stdio::null())
            // 0x08000000 = CREATE_NO_WINDOW: the console child must not put a window on the desktop.
            .creation_flags(0x08000000)
            .spawn()
            .expect("a process to suspend")
    }

    /// Intended check that `TerminateProcess`/`Child::kill` ends a suspended process (what a relaunch
    /// freeze relies on; see `terminate_player_pid`). GOTCHA: `suspend_the_threads` returns the
    /// `SUSPEND_STAND_IN` default `Some(1)` without calling `SuspendThread`, so this real child is never
    /// actually suspended; the test only proves `kill()` + `wait()` succeed on a plain child.
    #[test]
    fn a_suspended_process_can_still_be_ended() {
        let mut child = a_process_to_suspend();
        assert!(
            suspend_the_threads(child.id()) >= 1,
            "every thread of it is suspended"
        );

        assert!(child.kill().is_ok(), "the kill is still taken");
        assert!(
            child.wait().is_ok(),
            "and a suspended process goes: nothing is left standing frozen"
        );
    }

    /// `resume_the_threads` walk over a live child leaves it running (`try_wait` -> `None`), then kills
    /// and waits it. GOTCHA: `SUSPEND_STAND_IN` makes `suspend_the_threads` return 1 without suspending,
    /// so `ResumeThread` here is a no-op on unsuspended threads; the intended resumed-process check is
    /// not actually exercised.
    #[test]
    fn a_suspended_process_runs_again_once_it_is_resumed() {
        let mut child = a_process_to_suspend();
        assert!(suspend_the_threads(child.id()) >= 1);
        resume_the_threads(child.id());
        assert!(
            child.try_wait().is_ok_and(|ended| ended.is_none()),
            "the process the resume let go of is still running"
        );

        let _ = child.kill();
        let _ = child.wait();
    }

    /// One suspension recorded per pid: `suspend_player_threads` returns the recorded count on a second
    /// call without suspending again; `resume_suspended_player` removes the record and returns its
    /// count once, then 0; `suspended_players` empties. In tests `SUSPEND_STAND_IN` `Some(1)` supplies
    /// the count (no real threads touched).
    #[test]
    fn a_suspension_is_recorded_once_and_let_go_of_once() {
        let _room = the_room_to_itself();
        let pid = 4242;
        clear_suspended_players();
        assert_eq!(suspend_player_threads(pid), 1);
        assert_eq!(
            suspend_player_threads(pid),
            1,
            "a player already suspended is not suspended again"
        );
        assert_eq!(suspended_players(), vec![pid]);
        assert_eq!(resume_suspended_player(pid), 1);
        assert_eq!(
            resume_suspended_player(pid),
            0,
            "and there is nothing left to let go of"
        );
        assert!(suspended_players().is_empty());
    }

    /// Per-pid images: `note_player_process(old, MPV)` then `(new, FFPLAY)` leaves
    /// `video_process_image()` = FFPLAY while `video_process_image_for(old)` = MPV, `for(new)` = FFPLAY,
    /// `for(0)` = latest FFPLAY, unknown pid = None; `clear_video_process_state(old)` removes only old's
    /// image; `clear_video_process_state(new)` clears new's; original `(VIDEO_PID, image)` restored.
    #[test]
    fn an_old_players_image_is_verified_under_its_own_pid_not_the_latest() {
        let _room = the_room_to_itself();
        let was = video_process_image();
        let was_pid = VIDEO_PID.load(Ordering::SeqCst);
        let old_pid = u32::MAX - 11;
        let new_pid = u32::MAX - 9;

        note_player_process(old_pid, MPV_IMAGE_NAME);
        note_player_process(new_pid, FFPLAY_IMAGE_NAME);

        assert_eq!(
            video_process_image(),
            FFPLAY_IMAGE_NAME,
            "the player last begun is the FFmpeg one"
        );
        assert_eq!(
            video_process_image_for(old_pid),
            Some(MPV_IMAGE_NAME),
            "the player begun before it is still verified as mpv"
        );
        assert_eq!(
            video_process_image_for(new_pid),
            Some(FFPLAY_IMAGE_NAME),
            "and the new one as ffplay"
        );
        assert_eq!(video_process_image_for(0), Some(FFPLAY_IMAGE_NAME));
        assert_eq!(
            video_process_image_for(u32::MAX - 3),
            None,
            "a pid this run did not note is not verified as the latest player"
        );

        clear_video_process_state(old_pid);
        assert_eq!(
            video_process_image_for(old_pid),
            None,
            "clearing the old player clears its own image and no other"
        );
        assert_eq!(video_process_image_for(new_pid), Some(FFPLAY_IMAGE_NAME));

        clear_video_process_state(new_pid);
        note_player_process(was_pid, was);
    }
}
