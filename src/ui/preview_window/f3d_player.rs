//! Installed f3d viewer for a model preview: launch, window wait, frame strip and pointer forwarding.
//!
//! A model has no pixels of this app's: f3d renders it into its own window, booked as a player
//! (`VIDEO_PID`, `VIDEO_HWND`, `engine_processes`) so hover/pin roads reuse the film road: the
//! no-activate monitor (`ffplay_window::ensure_noactivate_monitor`), the hover and pin hosts
//! (`hover_film_host`, `pin_film_host`) and their DWM thumbnails (`pin_film_thumbnail`). Model previews
//! are therefore killable, pinnable, sweepable and promotable without a second road.
//!
//! f3d-specific parts:
//! - `f3d_render::launch_args` owns the whole command line (flags argued there).
//! - f3d 4.0.1 has no chrome-less flag or option; `strip_the_frame` removes the frame so window rect
//!   equals client rect, the rectangle `pin_film_thumbnail` crops from.
//! - A viewer's window is waited for: no window means no preview.
//!
//! INVARIANT: no viewer window is visible before this app shows it. f3d 4.0.1 is born visible at 0,0
//! (300x300 decorated, ~180 ms), moved to `--position`/`--resolution` ~30 ms later, with no no-show
//! flag. Launch uses `STARTUPINFO` `SW_HIDE` (`never_shown`) and `the_parking_origin` parks the window
//! past every display's right edge. `the_picture_window` recognises the hidden render window by that
//! parked origin. `show_the_window` is the first show: strip frame, hide, place at `box_`,
//! adopt/invisibilise when hosted, show.
//!
//! `launch` returns before the window exists. Waiting in the preview UI thread blocked the tick that
//! paints the loading spinner until after the wait; `watch_for_the_window` runs on a thread of its own
//! and calls `show_the_window` when the picture window appears.
//!
//! Pointer forwarding (`answer_a_models_band`): a pinned model's band is this app's window (a DWM
//! thumbnail of f3d), so press/drag/release/wheel are posted to f3d in its client coordinates. Never
//! sent: a sent message blocks this app's thread on the renderer (only the `WM_NULL` pump probe in
//! `the_engine_is_at_its_pump` is sent). Drag moves are coalesced to one in-flight move, always the
//! latest sample (`carry_a_models_turn`), because each move costs f3d a full frame.

use windows::Win32::Graphics::Gdi::ScreenToClient;
use windows::Win32::UI::Input::KeyboardAndMouse::{VK_LBUTTON, VK_MBUTTON, VK_RBUTTON};
use windows::Win32::UI::WindowsAndMessaging::{
    GetClientRect, SendMessageTimeoutW, GWL_STYLE, HTCLIENT, SMTO_ABORTIFHUNG, WM_LBUTTONDOWN,
    WM_LBUTTONUP, WM_MBUTTONDOWN, WM_MBUTTONUP, WM_MOUSEMOVE, WM_MOUSEWHEEL, WM_NCHITTEST, WM_NULL,
    WM_RBUTTONDOWN, WM_RBUTTONUP, WS_CAPTION, WS_MAXIMIZEBOX, WS_MINIMIZEBOX, WS_SYSMENU,
    WS_THICKFRAME,
};

use super::pin_trace::note_pin_trace;
use super::*;

/// Start bound for f3d's window: same duration as a film player's start
/// (`video_playback::VIDEO_START_WAIT_SECS`). Measured f3d 4.0.1 cold start: visible at 182 ms,
/// drawing at 307 ms.
#[cfg(not(test))]
const MODEL_START_WAIT: Duration = Duration::from_secs(VIDEO_START_WAIT_SECS);

/// Poll interval while f3d's window is missing: 5 ms, the monitor's start cadence
/// (`ffplay_window::ensure_noactivate_monitor`; `A_WINDOW_COMING_MS`). The watch thread holds no app
/// lock while sleeping.
#[cfg(not(test))]
const MODEL_WINDOW_POLL: Duration = Duration::from_millis(5);

/// Right-edge margin in pixels past the virtual desktop for a viewer's start position: 4096 keeps the
/// whole decorated window past every display (`the_parking_origin`).
const PARKING_MARGIN: i32 = 4096;

/// Start origin for a viewer's window: past the right edge of the whole virtual desktop.
///
/// WHY parked: f3d 4.0.1 is born visible at 0,0 and only moves to `--position` about 30 ms later;
/// `never_shown` hides it with `STARTUPINFO` `SW_HIDE`, and parking both keeps a viewer that ignores
/// the show state off every display and gives `the_picture_window` an exact origin to recognise the
/// hidden render window (a window begun at `box_` would leave only size to pick by).
/// UNIT: returns `(x, y)` = `(desktop.right + PARKING_MARGIN, desktop.top)`; position only, no size.
/// CONTRACT: `desktop` is passed in so the formula is testable for any monitor arrangement
/// (`a_parked_viewer_stands_off_every_display`). Measured 4.0.1: `--position` is honoured exactly
/// however far off the desktop it points.
fn the_parking_origin(desktop: ScreenBounds) -> (i32, i32) {
    (desktop.right + PARKING_MARGIN, desktop.top)
}

/// Begin f3d on `path` at `box_` (hover preview or pin band); return the `PlayerProcess` the player
/// road expects.
///
/// CONTRACT: `box_` is `ScreenRegion` `(left, top, right, bottom)`; placement and `note_the_box` use
/// `(box_.2 - box_.0, box_.3 - box_.1)`. `f3d_render::launch_args` receives the same `box_` and reads
/// `box_.2`/`box_.3` as `(width, height)` (GOTCHA in that fn: production passes right/bottom). Launch
/// position is `the_parking_origin`, not `box_`; the window starts hidden (`never_shown`).
///
/// Host decision before the window exists, same as `video_playback::start_video_playback_where`:
/// `pin_film_host::the_film_is_shown_in_a_host` for a pin; else when `allow_the_hover_host` and
/// `hover_film_host::the_hover_film_is_kept_in_a_host`, `hover_film_host::take_up_the_hover_film_host`
/// makes/takes up the hover host. Player recorded for host adoption with
/// `pin_film_host::note_hosted_player` or `hover_film_host::note_hover_film_host_player`; the host
/// handle is queried later by `Adoption::host`.
///
/// ORDER: spawn -> `f3d_load::note_the_launch` -> `f3d_load::drain_it` -> `note_the_box` -> trace ->
/// `ffplay_window::note_a_player_about_to_show` -> host player record -> `note_player_started`
/// (`F3D_NAME`, `our_loop = false`) -> (not test) `watch_for_the_window`. Returns before the window
/// exists; test build records the command only (`video_playback::spawn_a_player_never_shown`).
#[allow(clippy::too_many_arguments)] // The launch's facts, the same ones a player's launch is given.
pub(super) fn launch(
    path: &Path,
    box_: ScreenRegion,
    kind: Option<MediaType>,
    allow_the_hover_host: bool,
    for_a_hover: bool,
) -> Option<video_playback::PlayerProcess> {
    let program = f3d_render::program()?;
    let background = engine_render::current_background(crate::formats::routing::Backdrop::Image);

    let the_pins_film = pin_film_host::the_film_is_shown_in_a_host(path, kind);
    let hover_host = (!the_pins_film
        && allow_the_hover_host
        && hover_film_host::the_hover_film_is_kept_in_a_host(path))
    .then(|| unsafe { hover_film_host::take_up_the_hover_film_host(box_) })
    .flatten();
    // Whether the picture is drawn through a host at all; differs from holding a host handle now: a pin
    // host may not exist yet at launch, yet the window must still not be shown opaque (`show_the_window`).
    let into_a_host = the_pins_film || hover_host.is_some();

    let mut command = engine_processes::hidden_command(program);
    // GOTCHA: `launch_args` reads `box_.2`/`box_.3` as width/height, but `box_` is `ScreenRegion`
    // `(left, top, right, bottom)`: production currently passes right/bottom. Position = parking origin.
    let parking = the_parking_origin(displays::DESKTOPS.virtual_screen());
    command
        .args(f3d_render::launch_args(
            path,
            box_,
            parking,
            &f3d_render::background_argument(background),
        ))
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null());

    let mut player = video_playback::spawn_a_player_never_shown(&mut command)?;
    let pid = player.id();
    // Drain the report pipe from here on (`f3d_load`): its `100%` marker gates the hosted show
    // (`pin_film_thumbnail::the_source_drew`); an unread pipe blocks the writing viewer.
    f3d_load::note_the_launch(pid);
    if let Some(report) = player.take_the_report_stream() {
        f3d_load::drain_it(report, pid);
    }
    note_the_box(pid, box_);
    // First trace line of a model launch: pid, box, parking origin, hosted flag and `hidden at birth`
    // (no show before `show_the_window`; `never_shown`). Following lines: window found while hidden
    // (class/rect/visible), source adoption, registration, host show.
    note_pin_trace!(
        "model launch pid {pid} box {}x{}+{}+{} parked at {},{} hosted {} hidden at birth",
        box_.2 - box_.0,
        box_.3 - box_.1,
        box_.0,
        box_.1,
        parking.0,
        parking.1,
        into_a_host as u8,
    );

    // Marker for the eager style before show (`ffplay_window::eager_ex_style`): the class filter
    // matches only `mpv`/`SDL_app`, so a model viewer's marker expires unread (its window is
    // `vtkOpenGL`). A non-hosted f3d window is styled, raised and shown by `show_the_window` ->
    // `ffplay_window::apply_noactivate_to_hwnd`; f3d's window is unowned and not a tool window,
    // so otherwise it takes foreground and adds a taskbar button; a hover must never activate or
    // be listed.
    ffplay_window::note_a_player_about_to_show(pid, for_a_hover);

    // Record the host's player before the window exists: a hosted picture's wait must target this
    // process's source, not an older film's (`pin_film_host::note_hosted_player`,
    // `hover_film_host::note_hover_film_host_player`, `ffplay_window::host_for_a_hosted_player`).
    if the_pins_film {
        pin_film_host::note_hosted_player(pid, Some(path));
    } else if hover_host.is_some() {
        hover_film_host::note_hover_film_host_player(pid, path);
    }

    // Record `F3D_NAME` as `VIDEO_PID`'s image and in `engine_processes`; `our_loop = false` clears any
    // stale mpv loop tick (`video_playback::note_player_started`).
    video_playback::note_player_started(f3d_render::F3D_NAME, path, &player, box_, 0.0, false);

    // `launch` returns here, before the window exists (module doc): `watch_for_the_window` gets `box_`,
    // the hidden-window pick origin (`parking`) and the host kind (`Adoption`). The host handle is asked
    // again when the window is found, since a hover or pin may have let go of this player by then.
    #[cfg(not(test))]
    {
        let adoption = if the_pins_film {
            Adoption::ThePins
        } else if hover_host.is_some() {
            Adoption::TheHovers
        } else {
            Adoption::OwnWindow
        };
        note_pin_trace!(
            "model launch pid {pid} returned to the tick, window watched for at {},{} into {:?}",
            parking.0,
            parking.1,
            adoption,
        );
        watch_for_the_window(pid, box_, parking, adoption);
    }
    // Test build: `video_playback::spawn_a_player_never_shown` notes the command and returns a `Noted`
    // pid; no process/window exists and no watch thread runs (`watch_for_the_window` is `not(test)`).
    Some(player)
}

/// Place a launched viewer's window at `box_`: strip frame, hide, place, adopt/invisibilise or style,
/// show.
///
/// ORDER (each step matters):
/// 1. `strip_the_frame`: window rect becomes client rect; no frame is ever shown over `box_`.
/// 2. hide (`SW_HIDE`): already hidden via `never_shown`; kept because placement/style ignore show
///    state and a viewer may have changed its own.
/// 3. `place_the_window(window, box_)`.
/// 4. hosted (`into_a_host`): `pin_film_thumbnail::adopt_the_source` when `host` is `Some`, else
///    `pin_film_thumbnail::make_the_source_invisible` (host made later,
///    `ffplay_window::try_apply_noactivate_style` adopts it); then show `SW_SHOWNOACTIVATE`. The
///    source is visible but layered alpha 1 so the Shell keeps thumbnailing it: a hidden source stops
///    composing 18-71 ms after hide (`pin_film_thumbnail` module note).
///    Non-hosted: `ffplay_window::apply_noactivate_to_hwnd` styles, raises (unless
///    `video_playback::PlayerOrder::Leave`), and shows it; it also hides a collapsed pin's player.
///
/// CONTRACT: a hosted source is never seen on screen; only the host's DWM thumbnail is
/// (`pin_film_thumbnail`). Launch stays parked (`the_parking_origin`); this function moves the window
/// to `box_` and `apply_noactivate_to_hwnd` moves nothing (`SWP_NOMOVE | SWP_NOSIZE`).
#[cfg(not(test))]
pub(super) unsafe fn show_the_window(
    window: HWND,
    pid: u32,
    box_: ScreenRegion,
    into_a_host: bool,
    host: Option<HWND>,
) {
    unsafe { strip_the_frame(window) };
    let _ = unsafe { ShowWindow(window, SW_HIDE) };
    unsafe { place_the_window(window, box_) };
    if into_a_host {
        match host {
            Some(host) => unsafe { pin_film_thumbnail::adopt_the_source(window, pid, host) },
            // No host handle yet (pin host may be made later): still put the invisible-source style on
            // and show; `ffplay_window::try_apply_noactivate_style` adopts the visible source later.
            None => unsafe { pin_film_thumbnail::make_the_source_invisible(window) },
        }
        let _ = unsafe { ShowWindow(window, SW_SHOWNOACTIVATE) };
        note_pin_trace!(
            "model {:?} pid {} shown as a source at {}x{}+{}+{} (host {:?})",
            window,
            pid,
            box_.2 - box_.0,
            box_.3 - box_.1,
            box_.0,
            box_.1,
            host,
        );
        return;
    }
    // Non-hosted road: `ffplay_window::apply_noactivate_to_hwnd` is the one call that styles, raises
    // and shows a player's own window (it holds the raise under `video_playback::PlayerOrder::Leave`).
    // The Shell lists a window when shown, so a never-shown window is in no list yet: styling before
    // its show makes the style the list is made with (`ffplay_window::give_a_players_window_no_button`
    // pays the price for the player window already shown). The window is at `box_`; that call moves
    // nothing (`SWP_NOMOVE | SWP_NOSIZE`).
    unsafe { ffplay_window::apply_noactivate_to_hwnd(window) };
}

/// `(pid, (width, height))` of the box a model viewer was launched at; single slot, latest launch
/// wins. UNIT: pixels, each dimension clamped to >= 1 (`note_the_box`).
/// WHY: a model has no film `video-params` or probe size, so `pin_film_thumbnail::the_films_native_size`
/// yields `None` and `pin_film_thumbnail::adopt_the_source` falls back to `the_box_of_a_model`.
type ModelBox = (u32, (i32, i32));

static MODEL_BOX: Lazy<Mutex<Option<ModelBox>>> = Lazy::new(|| Mutex::new(None));

/// Record `pid`'s launch box in `MODEL_BOX` (`pid == 0` ignored); replaces any earlier model's box.
/// UNIT: `(width, height)` from `ScreenRegion` `(left, top, right, bottom)`, each `.max(1)`.
pub(super) fn note_the_box(pid: u32, box_: ScreenRegion) {
    if pid == 0 {
        return;
    }
    if let Ok(mut held) = MODEL_BOX.lock() {
        *held = Some((pid, ((box_.2 - box_.0).max(1), (box_.3 - box_.1).max(1))));
    }
}

/// Launch box `(width, height)` for `pid` when it is the recorded model viewer; `None` for any other
/// pid (see `MODEL_BOX`).
pub(super) fn the_box_of_a_model(pid: u32) -> Option<(i32, i32)> {
    MODEL_BOX
        .lock()
        .ok()
        .and_then(|held| *held)
        .filter(|(begun, _)| *begun == pid)
        .map(|(_, box_)| box_)
}

/// End a viewer whose window never came or that no owner holds: kill process, drop records, clear
/// player state.
/// ORDER: `ffplay_window::terminate_player_pid` (image-verified by pid; non-blocking) ->
/// `engine_processes::forget` -> `ffplay_window::clear_video_process_state` (clears `VIDEO_PID`/
/// `VIDEO_HWND` only if this pid, drops image, takes down hover host if it held pid). The watch
/// thread has no `Child` handle; the `PlayerProcess` returned to the caller does.
#[cfg(not(test))]
fn take_down(pid: u32) {
    ffplay_window::terminate_player_pid(pid);
    engine_processes::forget(pid);
    ffplay_window::clear_video_process_state(pid);
}

/// Host a launched viewer's window is adopted into when found (see `show_the_window`).
/// The host handle is queried at adoption time, not launch: a let-go host gives `None`; a pin host
/// may not be made yet (`Adoption::host`).
#[cfg(not(test))]
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Adoption {
    /// The pin's host (`pin_film_host::film_host`): picture on the pin's band.
    ThePins,
    /// The hover's host taken up by this launch (`hover_film_host::hover_film_host`).
    TheHovers,
    /// Non-hosted: f3d's window stands on the desktop by itself.
    OwnWindow,
}

#[cfg(not(test))]
impl Adoption {
    /// Whether the window is a hosted source rather than a standalone window.
    fn into_a_host(self) -> bool {
        self != Self::OwnWindow
    }

    /// Current host handle for this adoption kind, if still present.
    fn host(self) -> Option<HWND> {
        match self {
            Self::ThePins => pin_film_host::film_host(),
            Self::TheHovers => hover_film_host::hover_film_host(),
            Self::OwnWindow => None,
        }
    }
}

/// Outcome of one watch pass (see `the_watch_stands`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Watched {
    /// No window yet, process alive, start bound not reached: poll again.
    Waiting,
    /// Window found and still held: run `show_the_window`.
    Adopt(HWND),
    /// Window found but nothing holds `pid` any more: `take_down` unseen.
    LetGo,
    /// No window and (process dead or start bound elapsed): `take_down`.
    Never,
}

/// Decide `Watched` from one pass: `window`, `still_held`, `alive`, `out_of_time`.
/// INVARIANT: a found window takes precedence over `alive`/`out_of_time`: held -> `Adopt`, not held ->
/// `LetGo` (a window nobody holds must not be left on the desktop). With no window:
/// `!alive || out_of_time` -> `Never`, else `Waiting`.
fn the_watch_stands(
    window: Option<HWND>,
    still_held: bool,
    alive: bool,
    out_of_time: bool,
) -> Watched {
    if let Some(window) = window {
        return if still_held {
            Watched::Adopt(window)
        } else {
            Watched::LetGo
        };
    }
    if !alive || out_of_time {
        return Watched::Never;
    }
    Watched::Waiting
}

/// Whether any of the three owner records still names `pid`: the global `VIDEO_PID`, the pin host's
/// `pin_film_host::hosted_player_pid`, or the hover host's `hover_film_host::hover_film_host_player`.
/// CONTRACT: true if at least one record equals `pid`; records are cleared by their own teardown
/// paths (`ffplay_window::clear_video_process_state`, `pin_film_host::take_the_film_off_the_band`,
/// `hover_film_host::take_down_the_hover_film_host`).
fn the_player_is_still_held(
    pid: u32,
    the_hovers: u32,
    the_pins: Option<u32>,
    the_hosts: Option<u32>,
) -> bool {
    the_hovers == pid || the_pins == Some(pid) || the_hosts == Some(pid)
}

/// Snapshot of the three owner records for `the_player_is_still_held` as they stand now.
#[cfg(not(test))]
fn the_player_is_still_held_now(pid: u32) -> bool {
    the_player_is_still_held(
        pid,
        VIDEO_PID.load(Ordering::SeqCst),
        pin_film_host::hosted_player_pid(),
        hover_film_host::hover_film_host_player(),
    )
}

/// Spawn the thread that finds a launched viewer's window and adopts/shows it as soon as it appears.
///
/// WHY a dedicated thread, not `ffplay_window::ensure_noactivate_monitor`: the monitor's
/// `enum_windows_callback` skips hidden windows (`IsWindowVisible`), and its eager pass
/// (`the_films_window_callback`) matches film classes (`mpv`/`SDL_app`); a viewer is hidden until
/// `show_the_window` and its class is `vtkOpenGL`. `box_`, `parking` and `MODEL_START_WAIT` are also
/// per-launch facts.
///
/// INVARIANT: the pick is re-run every pass, never latched: f3d 4.0.1 makes transient `vtkOpenGL`
/// windows (120x0 and 300x300 measured) before the requested one (`the_picture_window`).
///
/// ORDER per pass: `a_viewers_windows_now` (no visibility filter) -> `the_picture_window` ->
/// `the_watch_stands` with `the_player_is_still_held_now`, `engine_processes::is_running`, deadline.
/// `Waiting`: sleep `MODEL_WINDOW_POLL`. `Adopt`: trace rect/class/`IsWindowVisible` (0 proves hidden)
/// then `show_the_window`. `LetGo`/`Never`: trace then `take_down`.
///
/// GOTCHA: nothing here waits on the preview pump: no `DwmFlush` (see
/// `pin_film_thumbnail::the_picture_is_composed_in`); `pin_film_thumbnail::adopt_the_source` asks
/// `the_films_native_size` before taking the `THUMBNAIL` lock, never under it.
#[cfg(not(test))]
fn watch_for_the_window(pid: u32, box_: ScreenRegion, parking: (i32, i32), adoption: Adoption) {
    std::thread::spawn(move || {
        let deadline = Instant::now() + MODEL_START_WAIT;
        let box_client = ((box_.2 - box_.0).max(0), (box_.3 - box_.1).max(0));
        loop {
            let windows = unsafe { a_viewers_windows_now(pid) };
            let stands = the_watch_stands(
                the_picture_window(&windows, parking, box_client),
                the_player_is_still_held_now(pid),
                engine_processes::is_running(pid),
                Instant::now() >= deadline,
            );
            match stands {
                Watched::Waiting => std::thread::sleep(MODEL_WINDOW_POLL),
                Watched::Adopt(window) => {
                    // Found while never shown: parking origin + launch `SW_HIDE` mean the pick matched
                    // a hidden window (`visible 0` is the proof). Trace rect/class before showing.
                    let rect = the_window_rect(window).unwrap_or_default();
                    note_pin_trace!(
                        "model window {:?} pid {} found at {}x{}+{}+{} class {} parking {},{} visible {}",
                        window,
                        pid,
                        rect.right - rect.left,
                        rect.bottom - rect.top,
                        rect.left,
                        rect.top,
                        the_class_of(window),
                        parking.0,
                        parking.1,
                        unsafe { IsWindowVisible(window) }.as_bool() as u8,
                    );
                    unsafe {
                        show_the_window(window, pid, box_, adoption.into_a_host(), adoption.host())
                    };
                    return;
                }
                other => {
                    note_pin_trace!("model pid {pid} {other:?}: the viewer is ended unseen");
                    take_down(pid);
                    return;
                }
            }
        }
    });
}

/// Window class of f3d's render window (`"vtkOpenGL"`): the exact discriminator among a viewer's
/// windows. Helpers never wear it (4.0.1: `NVOpenGLPbuffer` 2564x1020, IME windows); a pbuffer is
/// large, unowned and hidden, so position/size alone cannot exclude it (`the_picture_window`).
const THE_PICTURE_CLASS: &str = "vtkOpenGL";

/// One top-level window of a viewer, as the pick sees it.
/// UNIT: `left`/`top` = frame origin in screen px (`GetWindowRect`); `client` = `(width, height)` px
/// (`GetClientRect`); `class` = window class name.
struct ViewerWindow {
    window: HWND,
    class: String,
    left: i32,
    top: i32,
    client: (i32, i32),
}

/// Whether a candidate can be the picture before position/size ranking: class matches
/// `THE_PICTURE_CLASS` (ASCII case-insensitive) and client width and height are both > 0.
fn is_a_picture_window(candidate: &ViewerWindow) -> bool {
    candidate.class.eq_ignore_ascii_case(THE_PICTURE_CLASS)
        && candidate.client.0 > 0
        && candidate.client.1 > 0
}

/// Pick the picture window among a viewer's windows.
///
/// ORDER: 1) filter by `is_a_picture_window` (class + non-empty client); 2) prefer a window exactly
/// at `parking` (`the_parking_origin`; f3d honours `--position` and no other window is there);
/// 3) fallback before f3d moves it: class-matching candidates with client >= half `box_client` on both
/// axes, largest client area. 4.0.1 transients (120x0, 300x300) fail the size test at preview boxes.
///
/// shortcut: a box under twice 300x300 lets a transient pass the size test; the parking-origin rule
/// is primary. Upgrade if a viewer ever places two same-class windows at one origin (`find` takes the
/// first).
fn the_picture_window(
    windows: &[ViewerWindow],
    parking: (i32, i32),
    box_client: (i32, i32),
) -> Option<HWND> {
    let pictures = windows
        .iter()
        .filter(|candidate| is_a_picture_window(candidate));
    let parked = pictures
        .clone()
        .find(|candidate| (candidate.left, candidate.top) == parking);
    if let Some(parked) = parked {
        return Some(parked.window);
    }

    pictures
        .filter(|candidate| {
            candidate.client.0 >= box_client.0 / 2 && candidate.client.1 >= box_client.1 / 2
        })
        .max_by_key(|candidate| candidate.client.0 as i64 * candidate.client.1 as i64)
        .map(|candidate| candidate.window)
}

/// Every top-level window of `pid` as `ViewerWindow` (rect, client size, class); empty for `pid == 0`.
/// GOTCHA: deliberately does not ask `IsWindowVisible` (unlike `ffplay_window::enum_windows_callback`):
/// a viewer's window is hidden until `show_the_window`, so a visibility filter would never find it.
#[cfg(not(test))]
unsafe fn a_viewers_windows_now(pid: u32) -> Vec<ViewerWindow> {
    if pid == 0 {
        return Vec::new();
    }
    let mut data = ViewerWindows {
        pid,
        windows: Vec::new(),
    };
    let _ = unsafe {
        EnumWindows(
            Some(collect_a_viewers_windows),
            LPARAM(&mut data as *mut ViewerWindows as isize),
        )
    };
    data.windows
}

/// State passed through `EnumWindows` to `collect_a_viewers_windows` for one `pid`.
#[cfg(not(test))]
struct ViewerWindows {
    pid: u32,
    windows: Vec<ViewerWindow>,
}

#[cfg(not(test))]
unsafe extern "system" fn collect_a_viewers_windows(
    window: HWND,
    lparam: LPARAM,
) -> windows::Win32::Foundation::BOOL {
    // SAFETY: `lparam` is the `&mut ViewerWindows` passed by `a_viewers_windows_now`; returns `BOOL(1)`
    // to keep enumeration going (EnumWindows stops on 0).
    let data = unsafe { &mut *(lparam.0 as *mut ViewerWindows) };
    let mut window_pid: u32 = 0;
    unsafe { GetWindowThreadProcessId(window, Some(&mut window_pid)) };
    if window_pid != data.pid {
        return windows::Win32::Foundation::BOOL(1);
    }
    let Some(rect) = the_window_rect(window) else {
        return windows::Win32::Foundation::BOOL(1);
    };
    let mut client = RECT::default();
    if unsafe { GetClientRect(window, &mut client) }.is_err() {
        return windows::Win32::Foundation::BOOL(1);
    }
    data.windows.push(ViewerWindow {
        window,
        class: the_class_of(window),
        left: rect.left,
        top: rect.top,
        client: (
            (client.right - client.left).max(0),
            (client.bottom - client.top).max(0),
        ),
    });
    windows::Win32::Foundation::BOOL(1)
}

/// Window class name as a lossy `String` (`GetClassNameW` into a 64-u16 buffer); empty on failure.
/// Used by the pick (`THE_PICTURE_CLASS`) and the `found ... class` trace field.
#[cfg(not(test))]
fn the_class_of(window: HWND) -> String {
    let mut class: [u16; 64] = [0; 64];
    let named = unsafe { GetClassNameW(window, &mut class) };
    if named <= 0 {
        return String::new();
    }
    String::from_utf16_lossy(&class[..named as usize])
}

/// Frame rectangle of `window` in screen px (`GetWindowRect`); `None` on failure.
#[cfg(not(test))]
fn the_window_rect(window: HWND) -> Option<RECT> {
    let mut rect = RECT::default();
    unsafe { GetWindowRect(window, &mut rect) }
        .ok()
        .map(|_| rect)
}

/// Convert a window style to chrome-less: clear `WS_CAPTION`, `WS_THICKFRAME`, `WS_MINIMIZEBOX`,
/// `WS_MAXIMIZEBOX`, `WS_SYSMENU`; set `WS_POPUP`.
/// WHY applied after creation: f3d 4.0.1 has no chrome-less flag and no `ui.decorations` option
/// (checked against `--help` and by trying); stripping makes window rect == client rect, the crop
/// rectangle `pin_film_thumbnail` uses.
fn chrome_less_style(style: isize) -> isize {
    let frame = WS_CAPTION.0 as isize
        | WS_THICKFRAME.0 as isize
        | WS_MINIMIZEBOX.0 as isize
        | WS_MAXIMIZEBOX.0 as isize
        | WS_SYSMENU.0 as isize;

    (style & !frame) | WS_POPUP.0 as isize
}

/// Whether `style` already equals `chrome_less_style(style)` (no frame bits, `WS_POPUP` set).
fn is_chrome_less(style: isize) -> bool {
    chrome_less_style(style) == style
}

/// Strip the frame from a viewer's window if it still wears one, then apply the style change.
/// Safety: `window` is a valid window f3d created; only its style and frame-change notification are
/// changed.
pub(super) unsafe fn strip_the_frame(window: HWND) {
    let style = unsafe { GetWindowLongPtrW(window, GWL_STYLE) };
    if is_chrome_less(style) {
        return;
    }
    let _ = unsafe { SetWindowLongPtrW(window, GWL_STYLE, chrome_less_style(style)) };
    // A style changed behind the window's back is not presented until re-read; `SWP_FRAMECHANGED`
    // also drops the frame height from the window rect.
    let _ = unsafe {
        SetWindowPos(
            window,
            HWND::default(),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
        )
    };
}

/// Move/resize a viewer's window so its client covers `box_`, each axis clamped to >= 1 px; no
/// z-order or activation change (`SWP_NOZORDER | SWP_NOACTIVATE`).
/// Safety: `window` is f3d's window; only placement changes (frame already stripped).
#[cfg(not(test))]
unsafe fn place_the_window(window: HWND, box_: ScreenRegion) {
    let (left, top, right, bottom) = box_;
    let _ = unsafe {
        SetWindowPos(
            window,
            HWND::default(),
            left,
            top,
            (right - left).max(1),
            (bottom - top).max(1),
            SWP_NOZORDER | SWP_NOACTIVATE,
        )
    };
}

/// Engine window a model band's pointer/notch messages target; `None` for non-model media.
/// Kind is read from current media (`current_media_type_try`), not a stored flag: a retired player or
/// a film after a model says nothing about what the window draws. Pinned prefers
/// `pin_film_thumbnail::the_source_window` (`a_models_source`); otherwise `VIDEO_HWND`.
pub(super) fn the_models_window() -> Option<HWND> {
    a_models_window(
        current_media_type_try(),
        a_models_source(
            VIDEO_HWND.load(Ordering::SeqCst),
            pinned(),
            pin_film_thumbnail::the_source_window().map(|source| source.0 as isize),
        ),
    )
}

/// Window a model band is turned in: when `pinned`, prefer the pin host's thumbnail source over the
/// published handle (`VIDEO_HWND` is zero for a hosted player: `pin_film_host::note_hosted_player`;
/// source: `pin_film_thumbnail::the_source_window`). Otherwise return `published` (hover's
/// monitor-found window; a hover host's source is not turned).
fn a_models_source(published: isize, pinned: bool, source: Option<isize>) -> isize {
    if pinned {
        return source.unwrap_or(published);
    }
    published
}

/// Rule `the_models_window` applies: `Some` iff media is `MediaType::Model` and `window != 0`
/// (model mid-launch has no window yet).
fn a_models_window(kind: Option<MediaType>, window: isize) -> Option<HWND> {
    (a_model_takes_the_pointer(kind) && window != 0).then_some(HWND(window as *mut _))
}

/// Whether media `kind` forwards pointer messages to the engine: only `MediaType::Model`. Other kinds
/// draw into this app's window or are films whose band drags the pin (`pin_film_host::answer_a_host`).
/// All three mouse buttons belong to the scene (`BAND_BUTTONS`; f3d binds left=turn, middle=pan,
/// right=its own menu; wheel zooms via `post_a_notch_to_the_model`).
fn a_model_takes_the_pointer(kind: Option<MediaType>) -> bool {
    kind == Some(MediaType::Model)
}

/// Window (host or pin window) that took the down of an active model-band drag; 0 when none.
/// CONTRACT: that window posts the rest of the drag; `answer_a_models_band` ignores moves from the
/// other window of the pair.
/// WHY held separately: f3d takes capture on the posted down, so the release usually goes to f3d, not
/// to this app; the button level then ends the drag (`answer_a_models_band` move arm,
/// `settle_a_models_drag`).
static MODEL_DRAG: AtomicIsize = AtomicIsize::new(0);

/// `WM_*BUTTONDOWN` message that began the active turn (0 when none); its `BAND_BUTTONS` row fixes
/// key-state bit and VK. INVARIANT: only that button's release ends the turn
/// (`answer_a_models_band`, `end_the_models_drag`).
static MODEL_BUTTON: AtomicU32 = AtomicU32::new(0);

/// Latest drag point in the receiving band's client, packed as `a_point_in_a_message` produces
/// (`MODEL_MOVE`), and whether it has not been posted yet (`MODEL_MOVE_WAITING`).
/// WHY coalesced: the engine coalesces nothing; each posted move costs a full f3d frame (4.0.1:
/// ~31 ms at 480x360, ~70 ms at 900x700). Posting per sample builds a queue that outlives the hand
/// (scene glides, band unresponsive); the tick posts one move, always the latest
/// (`carry_a_models_turn`).
static MODEL_MOVE: AtomicIsize = AtomicIsize::new(0);
static MODEL_MOVE_WAITING: AtomicBool = AtomicBool::new(false);

/// Timeout in milliseconds for the sent `WM_NULL` pump probe (`the_engine_is_at_its_pump`); on
/// timeout the tick treats the engine as busy and leaves the pending move for a later tick.
const THE_ENGINE_IS_GIVEN: u32 = 10;

/// `MK_LBUTTON`, `MK_RBUTTON`, `MK_MBUTTON`: `wParam` key-state bits for press/move messages
/// (`BAND_BUTTONS`, `a_key_state_of`). Literals because the `windows` bindings gate `MK_*` behind a
/// feature this app does not otherwise enable.
const MK_LBUTTON: usize = 0x0001;
const MK_RBUTTON: usize = 0x0002;
const MK_MBUTTON: usize = 0x0010;

/// The three model-band buttons in L/M/R order: `(down_msg, up_msg, MK_bit, VK_code)`.
/// CONTRACT: all three are forwarded and none interpreted here; f3d's bindings decide meaning (left
/// turn, middle pan, right f3d menu). Row also supplies `the_drags_button_is_down`'s VK and
/// `a_key_state_of`'s bit. Only pin chrome above the band is this app's (`pin_band_is_the_models`).
const BAND_BUTTONS: [(u32, u32, usize, i32); 3] = [
    (
        WM_LBUTTONDOWN,
        WM_LBUTTONUP,
        MK_LBUTTON,
        VK_LBUTTON.0 as i32,
    ),
    (
        WM_MBUTTONDOWN,
        WM_MBUTTONUP,
        MK_MBUTTON,
        VK_MBUTTON.0 as i32,
    ),
    (
        WM_RBUTTONDOWN,
        WM_RBUTTONUP,
        MK_RBUTTON,
        VK_RBUTTON.0 as i32,
    ),
];

/// Handle model-band pointer messages instead of the pin: forwards press/drag/release to f3d.
/// Returns `None` for non-model media, a model with no window yet (`the_models_window()` is `None`),
/// and messages not listed below.
///
/// CONTRACT:
/// - `WM_NCHITTEST` -> `HTCLIENT`: the band gets the press instead of acting as a film band
///   (`pin_film_host::answer_a_host` answers films with `HTTRANSPARENT`).
/// - `WM_LBUTTONDOWN | WM_MBUTTONDOWN | WM_RBUTTONDOWN`: latch `MODEL_DRAG`/`MODEL_BUTTON`, clear
///   pending move, `SetCapture(host)`, post the down to f3d; returns 0.
/// - `WM_MOUSEMOVE`: only from the window that took the down; if the button level is up, end the drag
///   (`end_the_models_drag`) and return `None`; else only record the point (`note_the_bands_move`).
/// - `WM_*BUTTONUP`: only the matching `MODEL_BUTTON` release from the drag's window ends the turn;
///   other releases return `None` (they belong to f3d's capture).
///
/// Nothing activates or focuses anything: f3d gets posted messages without focus; the press is
/// consumed here before `pin_input::pinned_press_on` reaches pin caret/focus logic. Called by the
/// host (`pin_film_host::answer_a_host`, every msg) and the pin's window (`window_proc::window_proc`
/// MOVE/UP arms; `press_the_models_band` after chrome arms).
///
/// Safety: called from this app's own window procedure with that window's handle.
pub(super) unsafe fn answer_a_models_band(
    host: HWND,
    msg: u32,
    _wparam: WPARAM,
    lparam: LPARAM,
) -> Option<LRESULT> {
    let source = the_models_window()?;

    match msg {
        // CONTRACT: the band's client is entirely picture (chrome rows live in the pin's window,
        // `pin_input::pinned_press_on`); any point in it belongs to the scene.
        WM_NCHITTEST => Some(LRESULT(HTCLIENT as isize)),
        WM_LBUTTONDOWN | WM_MBUTTONDOWN | WM_RBUTTONDOWN => {
            // ORDER: latch `MODEL_DRAG`/`MODEL_BUTTON`, drop stale move, `SetCapture(host)`, then post
            // the down. f3d takes capture on that down for the later real moves; this capture covers
            // the gap before f3d processes it (`MODEL_DRAG`).
            MODEL_DRAG.store(host.0 as isize, Ordering::SeqCst);
            MODEL_BUTTON.store(msg, Ordering::SeqCst);
            // A move left unposted by the previous turn must not enter this one (`MODEL_MOVE`).
            MODEL_MOVE_WAITING.store(false, Ordering::SeqCst);
            let _ = unsafe { SetCapture(host) };
            unsafe { post_a_band_message(host, source, msg, message_point(lparam)) };
            Some(LRESULT(0))
        }
        WM_MOUSEMOVE => {
            if MODEL_DRAG.load(Ordering::SeqCst) != host.0 as isize {
                return None;
            }
            // Drag whose release went to f3d (it holds capture): button level up ends it here;
            // a latch left on would turn the scene under a hovering hand (`end_the_models_drag`).
            if !the_drags_button_is_down() {
                unsafe { end_the_models_drag(host, message_point(lparam)) };
                return None;
            }
            // Move is only noted, never posted here: each posted move is a full f3d frame, so the tick
            // posts the latest point when the engine is free (`carry_a_models_turn`).
            note_the_bands_move(message_point(lparam));
            Some(LRESULT(0))
        }
        WM_LBUTTONUP | WM_MBUTTONUP | WM_RBUTTONUP => {
            // INVARIANT: only the release of the button that began this turn ends it; a release of
            // another button returns `None` (f3d's capture handles it; `MODEL_BUTTON`).
            let in_hand = MODEL_DRAG.load(Ordering::SeqCst) == host.0 as isize;
            let ends_it = a_band_button_of(msg)
                .is_some_and(|(down, ..)| MODEL_BUTTON.load(Ordering::SeqCst) == down);
            if !in_hand || !ends_it {
                return None;
            }
            unsafe { end_the_models_drag(host, message_point(lparam)) };
            Some(LRESULT(0))
        }
        _ => None,
    }
}

/// End a model-band drag: post any pending move, then the turn's own up message, then clear state.
///
/// ORDER: read `release` from `MODEL_BUTTON`'s `BAND_BUTTONS` row (fallback `WM_LBUTTONUP`); post
/// pending `WM_MOUSEMOVE` first (`carry_a_models_turn`; scene ends where the hand let go), then post
/// `release`; clear `MODEL_DRAG`/`MODEL_BUTTON`; `ReleaseCapture()` only if `GetCapture() == host`
/// (f3d's own capture is released by f3d). INVARIANT: clearing the latch before posting the release
/// leaves the scene turning under a lifted hand. With `the_models_window()` `None`, the pending move
/// is dropped and state still clears.
unsafe fn end_the_models_drag(host: HWND, point: (i32, i32)) {
    let turn = MODEL_BUTTON.load(Ordering::SeqCst);
    let release = a_band_button_of(turn)
        .map(|(_, up, ..)| up)
        .unwrap_or(WM_LBUTTONUP);
    match the_models_window() {
        Some(source) => {
            if let Some(waiting) = take_the_bands_move() {
                unsafe { post_a_band_message(host, source, WM_MOUSEMOVE, waiting) };
            }
            unsafe { post_a_band_message(host, source, release, point) };
        }
        None => {
            let _ = take_the_bands_move();
        }
    }
    MODEL_DRAG.store(0, Ordering::SeqCst);
    MODEL_BUTTON.store(0, Ordering::SeqCst);
    if unsafe { GetCapture() } == host {
        let _ = unsafe { ReleaseCapture() };
    }
}

/// Record the latest drag point for the tick (`MODEL_MOVE`, packed `lParam` layout) and mark it
/// pending (`MODEL_MOVE_WAITING`; `carry_a_models_turn`).
fn note_the_bands_move(point: (i32, i32)) {
    MODEL_MOVE.store(a_point_in_a_message(point).0, Ordering::SeqCst);
    MODEL_MOVE_WAITING.store(true, Ordering::SeqCst);
}

/// Take the pending drag point (`MODEL_MOVE_WAITING` cleared), or `None` if none is pending.
fn take_the_bands_move() -> Option<(i32, i32)> {
    MODEL_MOVE_WAITING
        .swap(false, Ordering::SeqCst)
        .then(|| message_point(LPARAM(MODEL_MOVE.load(Ordering::SeqCst))))
}

/// Post the latest pending drag move to the engine when it is free (`settle_a_models_drag` calls
/// this each tick while the button is down).
///
/// INVARIANT: at most one move per tick, always the latest point (`MODEL_MOVE`). Measured 4.0.1:
/// posting every sample costs 31-70 ms per move at 480x360-900x700; f3d draws a frame per message, so
/// a queue outlives the gesture and delays the next press. System drags coalesce the same way. If
/// `the_models_window()` is `None`, drop the pending move.
unsafe fn carry_a_models_turn(host: HWND) {
    let Some(source) = the_models_window() else {
        let _ = take_the_bands_move();
        return;
    };
    if !MODEL_MOVE_WAITING.load(Ordering::SeqCst) {
        return;
    }

    // Probe BEFORE posting: the sent no-op is answered at the pump ahead of queued messages, so a
    // reply means a posted move is read next rather than queued behind a backlog.
    if !the_engine_is_at_its_pump(source) {
        return;
    }
    let Some(point) = take_the_bands_move() else {
        return;
    };
    unsafe { post_a_band_message(host, source, WM_MOUSEMOVE, point) };
}

/// Whether the engine window answers a sent `WM_NULL` within `THE_ENGINE_IS_GIVEN` ms
/// (`SendMessageTimeoutW`, `SMTO_ABORTIFHUNG`; nonzero = answered).
/// CONTRACT: a sent message reads pump responsiveness, not queue depth; it is answered at the pump
/// ahead of queued messages. A window whose thread has gone answers nothing -> `false` (nothing is
/// drawing it).
fn the_engine_is_at_its_pump(source: HWND) -> bool {
    let mut answer: usize = 0;
    let asked = unsafe {
        SendMessageTimeoutW(
            source,
            WM_NULL,
            WPARAM(0),
            LPARAM(0),
            SMTO_ABORTIFHUNG,
            THE_ENGINE_IS_GIVEN,
            Some(&mut answer),
        )
    };
    asked != LRESULT(0)
}

/// Per-tick settle (called from `src/ui/preview_window/event_loop.rs`): while a turn is active,
/// carry its latest move if the button level is still down, else end it (`end_the_models_drag`).
/// WHY: f3d holds capture after the posted down, so this app's windows usually never receive the
/// release; the button level is the only end signal (`answer_a_models_band` move arm checks too).
pub(super) fn settle_a_models_drag() {
    let host = MODEL_DRAG.load(Ordering::SeqCst);
    if host == 0 {
        return;
    }

    let host = HWND(host as *mut _);
    if the_drags_button_is_down() {
        unsafe { carry_a_models_turn(host) };
        return;
    }

    let point = the_pointer_in_the_band(host);
    unsafe { end_the_models_drag(host, point) };
}

/// Pointer position converted from screen to `host` client (`pin_input::cursor_screen_point` ->
/// `ScreenToClient`); `(0, 0)` when the pointer cannot be read.
fn the_pointer_in_the_band(host: HWND) -> (i32, i32) {
    let Some((x, y)) = pin_input::cursor_screen_point() else {
        return (0, 0);
    };

    let mut point = POINT { x, y };
    let _ = unsafe { ScreenToClient(host, &mut point) };
    (point.x, point.y)
}

/// Start a left-button turn on a model band at client `(x, y)`; returns whether current media is a
/// model (true even before a source window exists: press swallowed, not passed to pin drag).
/// CONTRACT: left button only; `pin_input::pinned_press_on` calls it after its chrome arms. Right and
/// middle presses arrive via `press_the_models_band_with` from `window_proc::window_proc` after
/// `pin_menu::pin_band_is_the_models` (right on chrome = menu; middle on chrome = nobody's).
pub(super) unsafe fn press_the_models_band(hwnd: HWND, x: i32, y: i32) -> bool {
    unsafe { press_the_models_band_with(hwnd, x, y, WM_LBUTTONDOWN) }
}

/// Start a turn for `msg` at pinned-window client `(x, y)`; returns `true` iff current media is a
/// model (`a_model_takes_the_pointer`), even when `answer_a_models_band` returns `None` (no window
/// yet). Caller has already excluded chrome (`pin_band_is_the_models` or `pinned_press_on`).
pub(super) unsafe fn press_the_models_band_with(hwnd: HWND, x: i32, y: i32, msg: u32) -> bool {
    if !a_model_takes_the_pointer(current_media_type_try()) {
        return false;
    }

    unsafe {
        answer_a_models_band(hwnd, msg, WPARAM(0), a_point_in_a_message((x, y)));
    }
    true
}

/// Whether the model on screen is f3d's own window under the pointer (not a hosted picture): not
/// pinned, current media is `MediaType::Model`, and no hover film host exists.
/// WHY: the middle press reaches f3d directly there, so the pin key must not also pin it
/// (`src/ui/preview_window/event_loop.rs`). When a hover host exists the host is transparent to the
/// pointer, so the press is this app's and the pin key answers it (`hover_film_host`).
pub(super) fn the_press_over_a_model_is_the_engines() -> bool {
    !pinned()
        && a_model_takes_the_pointer(current_media_type_try())
        && hover_film_host::hover_film_host().is_none()
}

/// Whether the button level of the active turn's button (`MODEL_BUTTON` -> `BAND_BUTTONS` VK;
/// fallback `VK_LBUTTON`) is down.
///
/// CONTRACT: reads the level with `GetKeyState(vk)` (`& 0x8000`), NOT `GetAsyncKeyState`: the async
/// call's press bit (bit 0) is spent by the first reader on any thread and belongs to the Explorer
/// hook's single pass (`src/shell/explorer_hook/input.rs::pinned_mouse_buttons`; `seam.rs`
/// publishes only the left button as `PIN_MEDIA_LEFT_DOWN`, so middle/right have no published
/// level to read). `GetKeyState` is this thread's message-queue-synchronised level and spends
/// nothing; the preview thread pumps its queue every tick and handles the band's own press
/// message (`pin_drag::the_left_button_is_down_now` asks the left button the same way). GOTCHA: f3d
/// takes capture on the posted down, so our queue sees no mouse moves/up while it holds capture; the
/// queue's level stays down (never stale-up) and the first pointer move over the pair updates it
/// and ends the turn in `answer_a_models_band`'s move arm (`end_the_models_drag`). Test override
/// first (`a_tests_own_button`); without one, test builds answer up (no desktop hand).
fn the_drags_button_is_down() -> bool {
    #[cfg(test)]
    if let Some(held) = a_tests_own_button() {
        return held;
    }

    let vk = a_band_button_of(MODEL_BUTTON.load(Ordering::SeqCst))
        .map(|(_, _, _, vk)| vk)
        .unwrap_or(VK_LBUTTON.0 as i32);
    #[cfg(not(test))]
    {
        unsafe { GetKeyState(vk) as u16 & 0x8000 != 0 }
    }
    #[cfg(test)]
    {
        let _ = vk;
        false
    }
}

/// Test override for `the_drags_button_is_down`: 0 = none, 1 = up (`Some(false)`), 2 = down
/// (`Some(true)`); see `stand_a_button_for_a_test`.
#[cfg(test)]
static A_TESTS_OWN_BUTTON: std::sync::atomic::AtomicU8 = std::sync::atomic::AtomicU8::new(0);

/// Stand in for the physical button level in tests: `Some(true)` holds, `Some(false)` releases,
/// `None` restores the live level (`the_drags_button_is_down`: `GetKeyState`, or up in test builds).
/// The button is not named: a test drives one drag at a time and `MODEL_BUTTON` carries the button.
#[cfg(test)]
pub(super) fn stand_a_button_for_a_test(held: Option<bool>) {
    let state = match held {
        None => 0,
        Some(false) => 1,
        Some(true) => 2,
    };
    A_TESTS_OWN_BUTTON.store(state, Ordering::SeqCst);
}

/// Test button override as `Some(true)`/`Some(false)` when set by `stand_a_button_for_a_test`, else
/// `None` (real machine).
#[cfg(test)]
fn a_tests_own_button() -> Option<bool> {
    match A_TESTS_OWN_BUTTON.load(Ordering::SeqCst) {
        1 => Some(false),
        2 => Some(true),
        _ => None,
    }
}

/// Map band-client `point` into `source`'s client (`the_point_in_the_source`), then `PostMessageW`
/// `msg` with `a_key_state_of(msg)` key-state and packed point; `false` if mapping/post fails.
unsafe fn post_a_band_message(host: HWND, source: HWND, msg: u32, point: (i32, i32)) -> bool {
    let Some(point) = (unsafe { the_point_in_the_source(host, source, point) }) else {
        return false;
    };
    // `wParam` key-state word: press/move carry the button's `MK_*` bit, release carries 0
    // (`a_key_state_of`, `BAND_BUTTONS`); f3d reads which button made the gesture from it.
    let held = WPARAM(a_key_state_of(msg));
    unsafe { PostMessageW(source, msg, held, a_point_in_a_message(point)).is_ok() }
}

/// Key-state word for a band message: press -> its own `MK_*` bit; `WM_MOUSEMOVE` -> `MODEL_BUTTON`'s
/// bit (0 if no turn); release/other -> 0 (`BAND_BUTTONS`, `a_band_button_of`).
fn a_key_state_of(msg: u32) -> usize {
    if msg == WM_MOUSEMOVE {
        return a_band_button_of(MODEL_BUTTON.load(Ordering::SeqCst))
            .map(|(_, _, held, _)| held)
            .unwrap_or(0);
    }

    a_band_button_of(msg)
        .filter(|(_, up, ..)| *up != msg)
        .map(|(_, _, held, _)| held)
        .unwrap_or(0)
}

/// `BAND_BUTTONS` row `(down, up, MK_bit, VK)` matching `msg` as down or up; `None` for any other
/// message (e.g. `WM_MOUSEMOVE`, `WM_MOUSEWHEEL`).
fn a_band_button_of(msg: u32) -> Option<(u32, u32, usize, i32)> {
    BAND_BUTTONS
        .iter()
        .copied()
        .find(|(down, up, ..)| *down == msg || *up == msg)
}

/// Map a point in `host`'s client to `source`'s client using `ClientToScreen` on both origins and
/// `GetClientRect(source)`; feeds `a_point_in_a_source`; `None` on any failed call.
unsafe fn the_point_in_the_source(
    host: HWND,
    source: HWND,
    point: (i32, i32),
) -> Option<(i32, i32)> {
    let mut band = POINT::default();
    let mut origin = POINT::default();
    let mut client = RECT::default();
    if !unsafe { ClientToScreen(host, &mut band) }.as_bool() {
        return None;
    }
    if !unsafe { ClientToScreen(source, &mut origin) }.as_bool() {
        return None;
    }
    if unsafe { GetClientRect(source, &mut client) }.is_err() {
        return None;
    }
    a_point_in_the_source(
        point,
        (band.x, band.y),
        (origin.x, origin.y),
        (client.right, client.bottom),
    )
}

/// Pure mapping of `point` from band client to engine client: `band_origin + point - source_origin`,
/// clamped to `source_client` via `a_point_in_a_client`; `None` if the source client is empty.
///
/// WHY mapped, not assumed equal: the band shows the Shell's crop of the source
/// (`pin_film_thumbnail`); resize or crop mismatch between moves would post the wrong point.
/// GOTCHA: out-of-source points clamp to the edge, never drop or go negative: f3d 4.0.1 reads a client
/// point outside its window as a press outside, while a hand run off the band still turns at the edge
/// it left (measured on 4.0.1).
fn a_point_in_the_source(
    point: (i32, i32),
    band_origin: (i32, i32),
    source_origin: (i32, i32),
    source_client: (i32, i32),
) -> Option<(i32, i32)> {
    a_point_in_a_client(
        (
            band_origin.0 + point.0 - source_origin.0,
            band_origin.1 + point.1 - source_origin.1,
        ),
        source_client,
    )
}

/// Clamp `point` into `0..=client - 1` per axis; `None` when either client axis is <= 0.
fn a_point_in_a_client(point: (i32, i32), client: (i32, i32)) -> Option<(i32, i32)> {
    if client.0 <= 0 || client.1 <= 0 {
        return None;
    }
    Some((
        point.0.clamp(0, client.0 - 1),
        point.1.clamp(0, client.1 - 1),
    ))
}

/// Pack client `point` into `lParam` form: low 16-bit word = x, high word = y (each truncated to i16).
fn a_point_in_a_message(point: (i32, i32)) -> LPARAM {
    LPARAM((((point.1 as u16 as u32) << 16) | point.0 as u16 as u32) as i32 as isize)
}

/// Pack wheel `notches` into `WM_MOUSEWHEEL` `wParam`: high 16-bit word = signed notch delta, low
/// word = 0 (key state). Negative notches are two's-complement in the high word.
fn a_notch_in_a_message(notches: i32) -> WPARAM {
    WPARAM(((notches as u16 as u32) << 16) as usize)
}

/// Forward a wheel notch at screen `point` to the model's engine window (`the_models_window`).
///
/// GOTCHA (measured 4.0.1): `WM_MOUSEWHEEL`'s point is a screen point, unlike drag client points. Map
/// with `ScreenToClient(source)`, clamp into the source client (`a_point_in_a_client`), map back with
/// `ClientToScreen`, then `PostMessageW(source, WM_MOUSEWHEEL, a_notch_in_a_message(notches),
/// a_point_in_a_message(packed))`. f3d's wheel is its camera zoom.
pub(crate) fn post_a_notch_to_the_model(point: POINT, notches: i32) {
    let Some(source) = the_models_window() else {
        return;
    };
    let mut local = point;
    let mut client = RECT::default();
    if !unsafe { ScreenToClient(source, &mut local) }.as_bool() {
        return;
    }
    if unsafe { GetClientRect(source, &mut client) }.is_err() {
        return;
    }
    let Some((x, y)) = a_point_in_a_client((local.x, local.y), (client.right, client.bottom))
    else {
        return;
    };
    let mut packed = POINT { x, y };
    if !unsafe { ClientToScreen(source, &mut packed) }.as_bool() {
        return;
    }
    let _ = unsafe {
        PostMessageW(
            source,
            WM_MOUSEWHEEL,
            a_notch_in_a_message(notches),
            a_point_in_a_message((packed.x, packed.y)),
        )
    };
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `the_parking_origin` is past `desktop.right` with >= 1920 px margin and level with
    /// `desktop.top`; deterministic across multi-monitor arrangements.
    #[test]
    fn a_parked_viewer_stands_off_every_display() {
        for desktop in [
            // Primary-only desktop.
            ScreenBounds {
                left: 0,
                top: 0,
                right: 1920,
                bottom: 1080,
            },
            // Display left of primary: shifts origin, not right edge.
            ScreenBounds {
                left: -1920,
                top: -300,
                right: 2560,
                bottom: 1440,
            },
            // Display above primary: negative top, source of vertical origin.
            ScreenBounds {
                left: 0,
                top: -2160,
                right: 3840,
                bottom: 2160,
            },
        ] {
            let (x, y) = the_parking_origin(desktop);

            assert!(
                x >= desktop.right,
                "the window is begun past the right edge of every display: {x} vs {}",
                desktop.right
            );
            assert!(
                x - desktop.right >= 1920,
                "with more margin than a display is wide, so no clamp can put it back on one"
            );
            assert_eq!(y, desktop.top, "and level with the desktop's own top edge");
            assert_eq!(
                the_parking_origin(desktop),
                (x, y),
                "the same desktop is the same place, pass after pass"
            );
        }
    }

    /// Test `ViewerWindow` of class `THE_PICTURE_CLASS`; see `other`.
    fn picture(handle: isize, left: i32, top: i32, client: (i32, i32)) -> ViewerWindow {
        other(THE_PICTURE_CLASS, handle, left, top, client)
    }

    fn other(class: &str, handle: isize, left: i32, top: i32, client: (i32, i32)) -> ViewerWindow {
        ViewerWindow {
            window: HWND(handle as *mut _),
            class: class.to_string(),
            left,
            top,
            client,
        }
    }

    /// `the_picture_window`: parked class-match wins, then largest class-match with client >= half the
    /// box; no visibility check. Class excludes `NVOpenGLPbuffer` (2564x1020) and `IME`; zero-height
    /// transient 120x0 fails the non-empty client test.
    #[test]
    fn the_picture_window_is_the_one_parked_where_the_launch_asked() {
        let parking = (6016, 0);
        let box_client = (800, 600);

        // 4.0.1 transients (120x0, 300x300) precede the requested window.
        assert_eq!(
            the_picture_window(
                &[
                    picture(0x11, 0, 0, (120, 0)),
                    picture(0x12, 0, 0, (300, 300)),
                    picture(0x13, 6016, 0, (800, 600)),
                ],
                parking,
                box_client,
            ),
            Some(HWND(0x13 as *mut _)),
            "the window standing at the parking origin is the one that was asked for"
        );
        assert_eq!(
            the_picture_window(
                &[
                    picture(0x11, 0, 0, (120, 0)),
                    picture(0x13, 6016, 0, (800, 600)),
                    picture(0x12, 0, 0, (300, 300)),
                ],
                parking,
                box_client,
            ),
            Some(HWND(0x13 as *mut _)),
            "whatever order the desktop hands them over in"
        );

        // Before f3d applies `--position`: only the size rule can identify the picture.
        assert_eq!(
            the_picture_window(
                &[
                    picture(0x11, 0, 0, (120, 0)),
                    picture(0x12, 0, 0, (300, 300)),
                    picture(0x13, 0, 0, (800, 600)),
                ],
                parking,
                box_client,
            ),
            Some(HWND(0x13 as *mut _)),
            "the largest window whose client is at least half the box is the picture"
        );
        assert_eq!(
            the_picture_window(
                &[
                    picture(0x11, 0, 0, (120, 0)),
                    picture(0x12, 0, 0, (300, 300))
                ],
                parking,
                box_client,
            ),
            None,
            "and a pass that finds only the transients has found no picture"
        );
        assert_eq!(
            the_picture_window(&[], parking, box_client),
            None,
            "a viewer that has made no window yet is no window to strip"
        );

        // 4.0.1 pbuffer (2564x1020, unowned) passes size rules; only the class rejects it.
        assert_eq!(
            the_picture_window(
                &[
                    other("NVOpenGLPbuffer", 0x15, 0, 0, (2564, 1020)),
                    picture(0x11, 0, 0, (120, 0)),
                    picture(0x12, 0, 0, (300, 300)),
                ],
                parking,
                box_client,
            ),
            None,
            "the largest window of the process is no picture when it is not of the class"
        );
        assert_eq!(
            the_picture_window(
                &[
                    other("NVOpenGLPbuffer", 0x15, 0, 0, (2564, 1020)),
                    other("NVOpenGLPbuffer", 0x16, 6016, 0, (2564, 1020)),
                    picture(0x13, 0, 0, (800, 600)),
                ],
                parking,
                box_client,
            ),
            Some(HWND(0x13 as *mut _)),
            "not even one standing where the launch asked its own window to stand"
        );
        assert_eq!(
            the_picture_window(&[other("IME", 0x17, 0, 0, (800, 600))], parking, box_client),
            None,
            "and a window of the process with a client the box's size is still not the picture"
        );

        // Parking origin outranks size: the small window at the origin wins.
        assert_eq!(
            the_picture_window(
                &[
                    picture(0x13, 0, 0, (800, 600)),
                    picture(0x14, 6016, 0, (300, 300)),
                ],
                parking,
                box_client,
            ),
            Some(HWND(0x14 as *mut _)),
            "the place is the discriminator, and the size only its fallback"
        );
    }

    /// `the_player_is_still_held`: true if any of `VIDEO_PID`/pin host/hover host names `pid`.
    /// `the_watch_stands`: a found window is `Adopt` if held else `LetGo`; with no window it is
    /// `Waiting` regardless of held.
    #[test]
    fn a_window_the_hover_still_holds_is_adopted_and_one_it_let_go_is_not() {
        let window = HWND(0x1234 as *mut _);
        let pid = 42;

        for (the_hovers, the_pins, the_hosts, held) in [
            (pid, None, None, true),
            (0, Some(pid), None, true),
            (0, None, Some(pid), true),
            (0, Some(9), Some(9), false),
            (0, None, None, false),
        ] {
            assert_eq!(
                the_player_is_still_held(pid, the_hovers, the_pins, the_hosts),
                held,
                "any one of the three records holding this player is this player still being somebody's: {the_hovers} {the_pins:?} {the_hosts:?}"
            );
            assert_eq!(
                the_watch_stands(Some(window), held, true, false),
                if held {
                    Watched::Adopt(window)
                } else {
                    Watched::LetGo
                },
                "and a window found is adopted only while one of them holds it"
            );
        }

        assert_eq!(
            the_watch_stands(None, false, true, false),
            Watched::Waiting,
            "a viewer with no window yet is still looked for, held or not"
        );
    }

    /// `the_watch_stands` with no window: `Waiting` while alive and inside the bound, `Never` when
    /// the bound elapsed or the process died. A present window is `Adopt` even if the process is dead.
    #[test]
    fn the_bound_ends_a_viewer_that_never_makes_a_window() {
        assert_eq!(
            the_watch_stands(None, true, true, false),
            Watched::Waiting,
            "inside the bound a viewer with no window yet is a wait that goes on"
        );
        assert_eq!(
            the_watch_stands(None, true, true, true),
            Watched::Never,
            "and one that made none in the time a start is given is no preview"
        );
        assert_eq!(
            the_watch_stands(None, true, false, false),
            Watched::Never,
            "as is a process that ended before it made one"
        );
        assert_eq!(
            the_watch_stands(Some(HWND(0x1234 as *mut _)), true, false, false),
            Watched::Adopt(HWND(0x1234 as *mut _)),
            "a window that is there is the picture, whatever the process behind it says"
        );
    }

    /// `a_point_in_the_source`: band client -> source client translation, clamped to
    /// `0..=size - 1`; `None` for an empty source client.
    #[test]
    fn a_bands_point_is_mapped_into_the_source_and_clamped_to_it() {
        let client = (600, 480);

        assert_eq!(
            a_point_in_the_source((10, 20), (100, 100), (100, 100), client),
            Some((10, 20)),
            "a band at the source is the source"
        );
        assert_eq!(
            a_point_in_the_source((10, 20), (200, 150), (180, 140), client),
            Some((30, 30)),
            "a band 20 right and 10 below the source is every point of it 20 right and 10 below"
        );
        assert_eq!(
            a_point_in_the_source((300, 240), (100, 100), (180, 140), client),
            Some((220, 200)),
            "and a point in the middle of the source is the middle of it however the band is placed"
        );

        assert_eq!(
            a_point_in_the_source((-40, 700), (100, 100), (100, 100), client),
            Some((0, 479)),
            "a point run off the band is the edge it left by, never a negative one"
        );
        assert_eq!(
            a_point_in_the_source((600, 480), (0, 0), (0, 0), client),
            Some((599, 479)),
            "and the last pixel of the source is the last one the mapping names"
        );
        assert_eq!(
            a_point_in_the_source((10, 10), (0, 0), (0, 0), (0, 0)),
            None,
            "a source with no client is no window to post to"
        );
    }

    /// Message packing: point = low word x / high word y (`a_point_in_a_message`,
    /// `message_utils::message_point`); wheel notch = signed delta in high word (`a_notch_in_a_message`).
    #[test]
    fn a_message_carries_its_point_and_its_notch_where_f3d_reads_them() {
        assert_eq!(a_point_in_a_message((0x1234, 0x5678)).0, 0x5678_1234);
        assert_eq!(message_point(a_point_in_a_message((300, 240))), (300, 240));

        assert_eq!(a_notch_in_a_message(120).0, 0x0078_0000);
        assert_eq!(a_notch_in_a_message(-120).0, 0xFF88_0000);
        assert_eq!(a_notch_in_a_message(0).0, 0);
    }

    /// Only `MediaType::Model` takes pointer messages (`a_model_takes_the_pointer`); `a_models_window`
    /// also requires a non-zero window handle. `Video`/`NativeVideo`/`StaticImage`/`None` -> false/None.
    #[test]
    fn a_model_takes_the_pointer_and_no_other_kind_does() {
        for kind in [
            MediaType::Video,
            MediaType::NativeVideo,
            MediaType::StaticImage,
        ] {
            assert!(
                !a_model_takes_the_pointer(Some(kind)),
                "{kind:?} is no scene"
            );
            assert_eq!(
                a_models_window(Some(kind), 0x1234),
                None,
                "and no band of it is"
            );
        }
        assert!(!a_model_takes_the_pointer(None));

        assert!(a_model_takes_the_pointer(Some(MediaType::Model)));
        assert_eq!(
            a_models_window(Some(MediaType::Model), 0x1234),
            Some(HWND(0x1234 as *mut _))
        );
        assert_eq!(
            a_models_window(Some(MediaType::Model), 0),
            None,
            "a model mid-launch is a band with nothing to turn in it yet"
        );
    }

    /// `a_models_source`: pinned -> `source` if present, else `published`; not pinned -> `published`
    /// (`VIDEO_HWND`; a hover host's source is not turned).
    #[test]
    fn a_pinned_models_band_is_turned_in_the_source_its_host_draws() {
        assert_eq!(
            a_models_source(0, true, Some(0x1234)),
            0x1234,
            "the pin's own source stands where a hosted player published no window"
        );
        assert_eq!(
            a_models_source(0x2000, true, Some(0x1234)),
            0x1234,
            "and it is the picture on the band, not an older player's window"
        );
        assert_eq!(
            a_models_source(0, true, None),
            0,
            "a pin whose picture has not been adopted yet has nothing to turn"
        );
        assert_eq!(
            a_models_source(0x2000, false, Some(0x1234)),
            0x2000,
            "a hover keeps the window the monitor found for it"
        );
        assert_eq!(
            a_models_source(0, false, Some(0x1234)),
            0,
            "and a hover's own host is nobody's to turn"
        );
    }

    /// Each `BAND_BUTTONS` row: down carries its own `MK_*` bit, up carries 0; `WM_MOUSEMOVE` carries
    /// the active `MODEL_BUTTON` row's bit (0 with no turn); move/wheel are not band buttons.
    #[test]
    fn a_bands_three_presses_are_carried_as_their_own_buttons() {
        for (down, up, held, _vk) in BAND_BUTTONS {
            assert_eq!(
                a_band_button_of(down).map(|facts| facts.0),
                Some(down),
                "a press is a button's own"
            );
            assert_eq!(a_band_button_of(up).map(|facts| facts.1), Some(up));
            assert_eq!(a_key_state_of(down), held, "a press carries its own bit");
            assert_eq!(a_key_state_of(up), 0, "and a release carries none");
        }
        assert_eq!(a_band_button_of(WM_MOUSEMOVE), None, "a move is no press");
        assert_eq!(a_band_button_of(WM_MOUSEWHEEL), None);

        // Move inherits the active turn's button bit via `MODEL_BUTTON`.
        MODEL_BUTTON.store(WM_MBUTTONDOWN, Ordering::SeqCst);
        assert_eq!(a_key_state_of(WM_MOUSEMOVE), MK_MBUTTON);
        MODEL_BUTTON.store(WM_RBUTTONDOWN, Ordering::SeqCst);
        assert_eq!(a_key_state_of(WM_MOUSEMOVE), MK_RBUTTON);
        MODEL_BUTTON.store(0, Ordering::SeqCst);
        assert_eq!(
            a_key_state_of(WM_MOUSEMOVE),
            0,
            "and nothing at all while no turn is on"
        );
    }

    /// `chrome_less_style` clears the five frame bits and sets `WS_POPUP`; `is_chrome_less` is true only
    /// for that result (idempotent).
    #[test]
    fn the_strip_takes_the_frame_and_leaves_the_window_alone_when_it_has_none() {
        let decorated =
            (WS_CAPTION.0 | WS_THICKFRAME.0 | WS_MINIMIZEBOX.0 | WS_MAXIMIZEBOX.0 | WS_SYSMENU.0)
                as isize;
        let bare = chrome_less_style(decorated);

        assert_eq!(bare & decorated, 0, "no bit of the frame is left on it");
        assert_eq!(
            bare & WS_POPUP.0 as isize,
            WS_POPUP.0 as isize,
            "and the window is a popup, which is what a chrome-less one is"
        );
        assert!(is_chrome_less(bare), "and a second strip is no change");
        assert!(!is_chrome_less(decorated));
    }
}
