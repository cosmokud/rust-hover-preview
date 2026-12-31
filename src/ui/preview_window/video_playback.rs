//! Film playback: launch (routing, args, host/bubble placement), the wait for a player's window and first frame, window ordering, and teardown.

use super::pin_trace::note_pin_trace;
use super::playback_trace::note_playback_trace;
use super::*;

/// SDL renderer every FFmpeg launch asks for (`RHP_FFPLAY_RENDERER` overrides; see `the_renderer_a_film_is_begun_with`).
///
/// WHY Direct3D 9 (`direct3d`), never 11: SDL presents D3D11 through a flip-model DXGI swapchain that Windows may promote to an independent-flip plane; the panel's adaptive sync then follows the film's 24-30 fps cadence (measured on a 24 fps film: blank interval 6.9 ms -> 20.7 ms and back, mixing 144 Hz and 48 Hz) and a VA panel's gamma moves with the rate (whole screen pulses). D3D9 uses the blt model, which the compositor copies into the desktop image (same film, same launch otherwise: 6.95 ms p50 / 7.03 ms max, steady 144 Hz). mpv's film and this app's own video route never flicker for the same reason: no flippable top-level swapchain.
///
/// WHY the name is given rather than left to SDL: SDL's driver order is SDL's to change; the composed road is a requirement, asked by name on every FFmpeg launch — hosted or not, pin or hover, because an unhosted FFmpeg window is as flippable as a hosted one.
const FFPLAY_RENDERER_VARIABLE: &str = "RHP_FFPLAY_RENDERER";
const FFPLAY_COMPOSED_RENDERER: &str = "direct3d";

/// Renderer an FFmpeg film is begun with: `RHP_FFPLAY_RENDERER` resolved by `the_renderer_asked_for` (the only reader of the variable).
pub(super) fn the_renderer_a_film_is_begun_with() -> String {
    the_renderer_asked_for(std::env::var(FFPLAY_RENDERER_VARIABLE).ok().as_deref())
}

/// Resolve the FFmpeg renderer: trimmed non-empty `asked_by_hand` wins verbatim (any SDL driver name: `software`, `opengl`, `direct3d11`, ...), blank or `None` -> `direct3d`.
///
/// WHY the hatch: a machine whose driver has no usable Direct3D 9 would otherwise show a black band; naming a flip-model renderer deliberately brings the panel flicker back. Parameter instead of an env read so a test is a call, not a process-wide env write.
pub(super) fn the_renderer_asked_for(asked_by_hand: Option<&str>) -> String {
    match asked_by_hand.map(str::trim) {
        Some(name) if !name.is_empty() => name.to_string(),
        _ => FFPLAY_COMPOSED_RENDERER.to_string(),
    }
}

/// Films whose most recently begun player is drawing subtitles: a sidecar beside the film or a copied track file out of it (`video_launch::subtitle_filter`; the film's own stream is never named).
///
/// Asked by the pin take-up `pin_playback::reload_adopted_subtitles`: a pin adopts a hover's player as it stands, so a player begun without subtitles keeps drawing without them; when a copy lands later the take-up asks `player_draws_subtitles` whether to preload subtitles for the next relaunch. Absence = the film's latest player is not drawing, or no film was noted.
static DRAWING_SUBTITLES: Lazy<Mutex<Vec<PathBuf>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Cap on `DRAWING_SUBTITLES`; at this length the list is cleared whole (same bound and reasoning as `audio_engine::MEASURING_GAIN_MAX_ENTRIES` / `hover_facts::MEASURING_MAX_ENTRIES`). A film dropped by the clear only loses its record: its next take-up preloads subtitles for its next relaunch (`pin_playback::preload_the_subtitles_for_the_next_relaunch`) — no relaunch now.
const DRAWING_SUBTITLES_MAX_ENTRIES: usize = 64;

/// Record whether the player just begun for `path` is drawing subtitles: removes `path` first, pushes it only when `drawing`. Every film launch calls this, so the entry always names the film's latest player (`player_draws_subtitles`, `pin_playback::reload_adopted_subtitles`).
pub(super) fn note_player_subtitles(path: &Path, drawing: bool) {
    let Ok(mut films) = DRAWING_SUBTITLES.lock() else {
        return;
    };

    films.retain(|held| held != path);

    if !drawing {
        return;
    }

    if films.len() >= DRAWING_SUBTITLES_MAX_ENTRIES {
        films.clear();
    }

    films.push(path.to_path_buf());
}

/// Whether the player most recently begun for `path` was recorded as drawing subtitles.
pub(super) fn player_draws_subtitles(path: &Path) -> bool {
    DRAWING_SUBTITLES
        .lock()
        .map(|films| films.iter().any(|held| held == path))
        .unwrap_or(false)
}

/// Hover loop switch (`CONFIG.video_loop`, default `DEFAULT_VIDEO_LOOP`), read when a player is started so the next preview follows the setting current at its launch.
pub(super) fn current_video_loop() -> bool {
    CONFIG
        .lock()
        .map(|cfg| cfg.video_loop)
        .unwrap_or(DEFAULT_VIDEO_LOOP)
}

/// Pinned film end-of-file mode (`CONFIG.pin_mode_video_end_of_file`, default `DEFAULT_PIN_MODE_VIDEO_END_OF_FILE`), read at launch and at each pass end. `Pause` holds at the top, `Loop` replays the film, `Continue` asks the walk for the next file (folder order, or random under the pin's shuffle; `video_retire::loop_ended_pinned_player`).
pub(super) fn current_pin_mode_video_end_of_file() -> PinEndOfFile {
    CONFIG
        .lock()
        .map(|cfg| cfg.pin_mode_video_end_of_file)
        .unwrap_or(DEFAULT_PIN_MODE_VIDEO_END_OF_FILE)
}

/// Whether `path`'s film loops by itself: pinned on `path` -> `pin_mode_video_end_of_file == Loop`, else the hover loop switch. Other modes play one pass; its end is answered by `video_retire::loop_ended_pinned_player`.
pub(super) fn pin_video_loops(path: &Path) -> bool {
    if pinned() && pinned_path().as_deref() == Some(path) {
        current_pin_mode_video_end_of_file() == PinEndOfFile::Loop
    } else {
        current_video_loop()
    }
}

/// Whether `path` is the pinned film whose `End of File -> Pause` is held at its first frame over mpv's pipe.
///
/// CONTRACT: true iff `pinned() && pinned_path() == Some(path) && current_pin_mode_video_end_of_file() == PinEndOfFile::Pause && video_route(path) == VideoRoute::Mpv`. The tick passes `pin_video_loops(film) || pin_video_pauses_at_the_top(film)` as the wrap permission (`event_loop` -> `video_hw::video_loop_tick`), whose mpv arm seeks to the top then calls `mpv_ipc::set_paused(true)`; `pin_playback::toggle_pinned_playback` resumes with one `set_paused(false)` and no seek.
///
/// WHY held at the top, not left at the end: a seek against a player stopped at EOF restarts mpv's whole chain (measured mpv 0.41.0 log: `hr-seek, skipping to 0.000000`, `Reinit context to 320x240`, `first video frame after restart shown`) and the host thumbnail loses the picture (the band shows the desktop meanwhile). `video_launch::REWIND_MARGIN_SECS` (0.1 s) wraps early while the film is still playing, so the seek is the ordinary wrap.
///
/// WHY the route is part of the predicate: players below mpv cannot be told to rewind by key; the tick's non-mpv rewind arm relaunches one playing from `video_launch::rewind_launch_seconds()`, so a `Pause` routed there would play again pass after pass. Instead ffplay's `Pause` is restarted held at the top a tick early by `video_retire::loop_ended_pinned_player` (or held by `video_key_pause` / `pin_playback::hold_pinned_player_without_a_key` when caught at the end), and the media engine's `video_retire::NativePassEnd::Hold` seeks to the top and pauses.
pub(super) fn pin_video_pauses_at_the_top(path: &Path) -> bool {
    pinned()
        && pinned_path().as_deref() == Some(path)
        && current_pin_mode_video_end_of_file() == PinEndOfFile::Pause
        && video_route(path) == VideoRoute::Mpv
}

/// The player a preview holds: a real process this app began, or — under test — the odd stand-in id one would have been given.
///
/// INVARIANT: all variants are treated alike by callers: `id()` is the booking/kill identity (`note_player_started`), `handle()` is the owned process handle `exit_confirmed` waits on. A test run must begin no process, so its seam notes an id instead (`spawn_player`); a noted id can never end a real process: `ffplay_window::terminate_player_pid` verifies the recorded image, and Windows pids are multiples of four while noted ids are odd (`next_noted_pid`).
pub(super) enum PlayerProcess {
    /// The player this app began.
    #[cfg_attr(test, allow(dead_code))]
    Started(Child),
    /// A player begun by hand with a `STARTUPINFO` that hides its window until this app shows it: process handle, booked id, and the loading-report pipe (`never_shown`). WHY hand-rolled: `std::process::Command` cannot carry a show state, and the model viewer (f3d) is born visible (`f3d_player`).
    NeverShown(never_shown::NeverShown),
    /// The warm mpv resident serving this hover: an id only; the resident owns the process, so nothing here may end it (`mpv_resident`).
    #[cfg(not(test))]
    Served(u32),
    /// Test stand-in: an id with no process behind it.
    #[cfg(test)]
    Noted(u32),
}

impl PlayerProcess {
    /// The handle a hover is given for the resident serving it: `Served(pid)` in release, `Noted(pid)` under test (a test run begins no process, `spawn_player`), so every road downstream treats a served hover like an ordinary player.
    pub(super) fn for_the_resident(pid: u32) -> Self {
        #[cfg(not(test))]
        {
            Self::Served(pid)
        }
        #[cfg(test)]
        {
            Self::Noted(pid)
        }
    }

    /// The id the player is booked in and ended under.
    pub(super) fn id(&self) -> u32 {
        match self {
            Self::Started(child) => child.id(),
            Self::NeverShown(begun) => begun.pid,
            #[cfg(not(test))]
            Self::Served(pid) => *pid,
            #[cfg(test)]
            Self::Noted(pid) => *pid,
        }
    }

    /// Whether the player has ended: `Ok(None)` while still running (`Started`/`NeverShown` forward to the child; `Served`/`Noted` never end).
    pub(super) fn try_wait(&mut self) -> std::io::Result<Option<std::process::ExitStatus>> {
        match self {
            Self::Started(child) => child.try_wait(),
            Self::NeverShown(begun) => begun.try_wait(),
            // Served: the resident owns the process and reports when it has gone.
            #[cfg(not(test))]
            Self::Served(_) => Ok(None),
            #[cfg(test)]
            Self::Noted(_) => Ok(None),
        }
    }

    /// Hand over the player's stdout log pipe once: mpv's traced launch pipes stdout (`player_logs::drain_a_player_log` is its only reader; a full pipe blocks the player). `NeverShown`/`Served`/`Noted` have none; ffplay's stdout is `Stdio::null()`.
    pub(super) fn take_log_stream(&mut self) -> Option<std::process::ChildStdout> {
        match self {
            Self::Started(child) => child.stdout.take(),
            Self::NeverShown(_) => None,
            #[cfg(not(test))]
            Self::Served(_) => None,
            #[cfg(test)]
            Self::Noted(_) => None,
        }
    }

    /// Hand over the loading-report pipe of a hand-begun viewer once (`NeverShown` only; drained by `f3d_load::drain_it`). Same one-shot contract as `take_log_stream`; it is a `File` pipe this app made, not a `Command`'s stdout (`never_shown`).
    pub(super) fn take_the_report_stream(&mut self) -> Option<std::fs::File> {
        match self {
            Self::NeverShown(begun) => begun.report.take(),
            Self::Started(_) => None,
            #[cfg(not(test))]
            Self::Served(_) => None,
            #[cfg(test)]
            Self::Noted(_) => None,
        }
    }

    /// The real process handle, where this player owns one (`Started`/`NeverShown`); `None` for `Served`/`Noted`, which have no process this handle can wait on or end.
    fn handle(&self) -> Option<HANDLE> {
        match self {
            Self::Started(child) => {
                use std::os::windows::io::AsRawHandle;
                Some(HANDLE(child.as_raw_handle()))
            }
            Self::NeverShown(begun) => {
                use std::os::windows::io::AsRawHandle;
                Some(HANDLE(begun.process.as_raw_handle()))
            }
            #[cfg(not(test))]
            Self::Served(_) => None,
            #[cfg(test)]
            Self::Noted(_) => None,
        }
    }

    /// Whether the process is already gone, via a zero-timeout `WaitForSingleObject` on the held handle; `None` when there is no handle (`Served`/`Noted`).
    ///
    /// WHY: teardown only requests a kill and never waits (`kill_player_process`; `Child::kill`, `NeverShown::kill` return at once), so a player still standing — holding its audio endpoint — is observable only here; `playback_trace::a_kill` prints it (`-` for `None`).
    pub(super) fn exit_confirmed(&self) -> Option<bool> {
        let handle = self.handle()?;
        // SAFETY: `handle` is a live process handle owned by this `PlayerProcess`, not closed; the zero-millisecond wait only reads whether it has signalled.
        Some(unsafe { WaitForSingleObject(handle, 0) } == WAIT_OBJECT_0)
    }

    /// Whether the player has not ended yet, read **without reaping** it: `Served`/`Noted` have no
    /// handle and never end (`true`), `Started`/`NeverShown` answer `exit_confirmed() != Some(true)`
    /// (the same zero-time wait `exit_confirmed` makes, no state touched).
    ///
    /// WHY: `ffplay_window::is_video_process_running` is a reaper — on an exited child it clears
    /// `media.video_process`/`VIDEO_PID` and forgets the process record. A pure "is a player there"
    /// question asked from the tick's volume path (`ffplay_window::ffplay_holds_the_level` through
    /// `pin_level_is_immediate`) must NOT consume the exit `audio_engine::wrap_audio_player` needs to
    /// apply `End of File`: the reaped exit left a pinned ffplay sound wedged forever at its end
    /// (card `4:29 / 4:29`, silence, no jump).
    pub(super) fn is_running(&self) -> bool {
        self.exit_confirmed() != Some(true)
    }

    /// Hand over the player's stderr pipe once, where the launch made one: FFmpeg's player only (`Started`), piped iff `drain_the_pipe = playback_trace::asked() || audio_guard::guarded(Engine::Ffplay, for_a_hover, volume)` (drained by `player_logs::drain_a_players_errors`). mpv logs to stdout (`take_log_stream`) and its stderr is `Stdio::null()`.
    pub(super) fn take_error_stream(&mut self) -> Option<std::process::ChildStderr> {
        match self {
            Self::Started(child) => child.stderr.take(),
            Self::NeverShown(_) => None,
            #[cfg(not(test))]
            Self::Served(_) => None,
            #[cfg(test)]
            Self::Noted(_) => None,
        }
    }

    /// End the player where there is a process to end (`Child::kill`, `NeverShown::kill`).
    pub(super) fn kill(&mut self) -> std::io::Result<()> {
        match self {
            Self::Started(child) => child.kill(),
            Self::NeverShown(begun) => begun.kill(),
            // GOTCHA: `Served` is a no-op and unreachable through `kill_player_process` — a resident is stopped via `mpv_resident::finish` (process stays alive) or, once a pin took it over, ended by `ffplay_window::terminate_player_pid`; `Noted` is no process.
            #[cfg(not(test))]
            Self::Served(_) => Ok(()),
            #[cfg(test)]
            Self::Noted(_) => Ok(()),
        }
    }
}

/// Begin the player a launch built its command for, or — in the test build — note that one would have been begun and begin nothing.
///
/// Compile-time split (`cfg(test)`), so the release binary carries no test arm; the launch books the player in through `note_player_started` on either road.
#[cfg(not(test))]
pub(super) fn spawn_player(command: &mut std::process::Command) -> Option<PlayerProcess> {
    // ORDER: note the foreground window before the player exists — a player's window is created activated and styled only afterwards, so it would take the keyboard from whatever had it and nothing would give it back (`pin_lifecycle::note_the_foreground_before_a_player`, returned by `pin_lifecycle::give_the_foreground_back_from`).
    pin_lifecycle::note_the_foreground_before_a_player();
    // INVARIANT: publish "a player may be running" before spawning so the Explorer hook cannot read the run as playerless while a spawn is in flight (`src/app/seam.rs::A_PLAYER_MAY_BE_RUNNING`, `publish_a_player_may_be_running`); a failed spawn refreshes it.
    crate::app::seam::publish_a_player_may_be_running(true);
    let spawned = command.spawn().ok().map(PlayerProcess::Started);
    if spawned.is_none() {
        refresh_a_player_may_be_running();
    }
    spawned
}

/// Test builds only: whether `spawn_player` really spawns (only the loop watching real windows sets this). Default false notes players, keeping every other test off the desktop; same idea as `mpv_ipc::WRITE_TO_A_REAL_PIPE`.
#[cfg(test)]
static SPAWN_REAL_PLAYER: AtomicBool = AtomicBool::new(false);

/// Test builds only: switch `spawn_player` between real spawns and noting.
#[cfg(test)]
pub(super) fn spawn_real_player(real: bool) {
    SPAWN_REAL_PLAYER.store(real, Ordering::SeqCst);
}

/// Test build's launch: note the command (`note_the_command`) and return a `Noted` id, or spawn for real when `SPAWN_REAL_PLAYER` is set.
#[cfg(test)]
pub(super) fn spawn_player(command: &mut std::process::Command) -> Option<PlayerProcess> {
    note_the_command(command);
    if SPAWN_REAL_PLAYER.load(Ordering::Acquire) {
        pin_lifecycle::note_the_foreground_before_a_player();
        return command.spawn().ok().map(PlayerProcess::Started);
    }
    Some(PlayerProcess::Noted(next_noted_pid()))
}

/// Begin a process whose window the program never shows (`STARTUPINFO` `SW_HIDE`, `never_shown::spawn`), or — under test — note the command and begin nothing. Same contract and compile-time split as `spawn_player`; what a test reads back is the recorded launch command.
#[cfg(not(test))]
pub(super) fn spawn_a_player_never_shown(
    command: &mut std::process::Command,
) -> Option<PlayerProcess> {
    // No foreground is noted here: a never-shown window cannot take it (the note exists to give back a keyboard a player's own window took; see `spawn_player`).
    crate::app::seam::publish_a_player_may_be_running(true);
    let spawned = never_shown::spawn(command).map(PlayerProcess::NeverShown);
    if spawned.is_none() {
        refresh_a_player_may_be_running();
    }
    spawned
}

/// Test build's hand-launch: note the command and return a `Noted` id.
#[cfg(test)]
pub(super) fn spawn_a_player_never_shown(
    command: &mut std::process::Command,
) -> Option<PlayerProcess> {
    note_the_command(command);
    Some(PlayerProcess::Noted(next_noted_pid()))
}

/// Record the program, arguments and environment of a test-build launch into `LAST_SPAWNED_COMMAND`.
#[cfg(test)]
fn note_the_command(command: &std::process::Command) {
    let program = command.get_program().to_string_lossy().into_owned();
    let args = command
        .get_args()
        .map(|arg| arg.to_string_lossy().into_owned())
        .collect();
    let env = command
        .get_envs()
        .map(|(key, value)| {
            (
                key.to_string_lossy().into_owned(),
                value.map(|value| value.to_string_lossy().into_owned()),
            )
        })
        .collect();
    if let Ok(mut last) = LAST_SPAWNED_COMMAND.lock() {
        *last = Some(LaunchedCommand { program, args, env });
    }
}

/// Last command recorded by `note_the_command`; tests take it with `take_last_spawned_command`.
#[cfg(test)]
pub(super) struct LaunchedCommand {
    pub(super) program: String,
    pub(super) args: Vec<String>,
    pub(super) env: Vec<(String, Option<String>)>,
}

#[cfg(test)]
static LAST_SPAWNED_COMMAND: Lazy<Mutex<Option<LaunchedCommand>>> = Lazy::new(|| Mutex::new(None));

#[cfg(test)]
pub(super) fn take_last_spawned_command() -> Option<LaunchedCommand> {
    LAST_SPAWNED_COMMAND
        .lock()
        .ok()
        .and_then(|mut last| last.take())
}

/// Next test stand-in id: odd (`u32::MAX` decremented by 2), never a real Windows pid (multiples of four), so `ffplay_window::terminate_player_pid` refuses it twice over (`PlayerProcess`).
#[cfg(test)]
fn next_noted_pid() -> u32 {
    static NEXT: AtomicU32 = AtomicU32::new(u32::MAX);
    NEXT.fetch_sub(2, Ordering::Relaxed)
}

/// Where a player's window is launched: `(x, y)` normally; while the pin is a bubble, the same box shifted wholly left of the desktop (`x = SM_XVIRTUALSCREEN - width.max(1) - 1`, y and size unchanged).
///
/// WHY off-desktop instead of hidden: a player shows its own window as soon as it has one, before the monitor's hide pass (`ffplay_window::apply_noactivate_to_hwnd`) and before it has drawn anything, so a window at the band would flash a black rectangle over the desktop. The bubble paints its own picture from decoded frames (`bubble_stream::latest_frame`), so the player's window is wanted nowhere on screen until the pin is restored (`pin_bubble::restore_pin` re-places siblings as it shows the window). Size is kept because a player renders at the size it was begun at; only the place moves. Hovers are never moved (no bubble, `pin_model::pin_is_collapsed`).
pub(super) fn bubble_players_box(x: i32, y: i32, width: i32) -> (i32, i32) {
    if !(pinned() && pin_is_collapsed()) {
        return (x, y);
    }

    let left = unsafe { GetSystemMetrics(SM_XVIRTUALSCREEN) };
    let right_of_the_desktop = left - width.max(1) - 1;
    (right_of_the_desktop, y)
}

/// FFmpeg `-vf` chain from probed geometry: `crop=w:h:x:y` (raw-frame pixels) where cropdetect settled on one, then `scale=<displayed_w>:<displayed_h>,setsar=1` only when the displayed pair differs from the raw frame pair; `None` when neither is needed or the film was never measured.
///
/// WHY scale to the displayed shape instead of `setsar=1` alone: `setsar=1` discards the pixel aspect rather than applying it (a 1080x1080 frame meant as a 9:16 portrait pixel would be drawn square). Scaling to `geometry.width/height` squares the pixels and matches the box the film is placed at (`dimensions::video_box`), so the player letterboxes and resamples nothing. The crop leads in the frame's own pixels; the subtitles filter is appended after this chain so lettering is not cropped (`start_video_playback_where`).
///
/// WHY no chain for an ordinary film: a file that needs neither a crop nor squaring keeps the filter-less argv it always had; an unmeasured film plays as the file holds it.
fn the_video_chain(measured: Option<&VideoGeometry>) -> Option<String> {
    let geometry = measured?;
    let mut chain: Vec<String> = Vec::new();
    if let Some(crop) = geometry.crop {
        chain.push(format!(
            "crop={}:{}:{}:{}",
            crop.width, crop.height, crop.x, crop.y
        ));
    }
    // GOTCHA: equal displayed and raw frame pairs mean square pixels and no crop shape change (`geometry.width/height` = displayed shape, `video_probe::probe_video_geometry`), so a `scale` here would be an identical-in/identical-out copy.
    if (geometry.width, geometry.height) != (geometry.frame_width, geometry.frame_height) {
        chain.push(format!(
            "scale={}:{},setsar=1",
            geometry.width, geometry.height
        ));
    }

    (!chain.is_empty()).then(|| chain.join(","))
}

/// Start a film's player for preview (`start_video_playback_where`: mpv, ffplay or f3d by `video_hw::video_route` / kind), at `volume` (clamped 0..=100) with measured loudness gain folded in when `Normalize` is on for videos (`audio_engine::normalizing_video`).
///
/// CONTRACT: `volume`, `subtitle` and `hold` are caller-supplied launch facts, not config reads. Hover launches pass `current_video_volume()` and `subtitle = None` (the player's own default track); pins pass `pin_chrome_layout::pinned_level(false)` (a film's `PinVolume::level` via `pin_level_for`; hand moves update it, and under Remember Level `remember_pin_volume`/`save_remembered_pin_volume` also write it back to config/file) and `pin_playback::pinned_subtitle()`.
///
/// CONTRACT: `hold = true` is the hover->pin handover only (`pin_playback::begin_the_pinned_film_at_the_hovers_frame` -> `relaunch_pinned_player` with `handover = true`): begin standing paused on the frozen hover's frame. Only the mpv arm consumes it (`start_mpv_video_playback` -> `video_launch::mpv_args`); ffplay has no pause-to-begin or exact seek, and a hover take-up never reaches ffplay with `hold` (its ffplay player is adopted, or restarted without handover: `pin_playback::begin_the_adopted_film_in_the_host`).
///
/// CONTRACT: `kind` is the launching file's media kind where the caller knows it before the media slot changes: `pin_install::swap_pinned_media` passes `Some(file.media.media_type)` because `pin_film_host::the_film_is_shown_in_a_host` resolves `kind.or_else(current_media_type)` and `CURRENT_MEDIA` still holds the outgoing film during a swap. `pin_playback::relaunch_pinned_player` passes `Some(MediaType::Model)` from the Model arm of `begin_the_adopted_film_in_the_host` (a model relaunch must reach `f3d_player::launch`) and `None` from every video relaunch. `None` asks the media on screen for the host question, but GOTCHA: the model branch tests `kind == Some(MediaType::Model)` literally and never resolves `current_media_type`, so any model launch (`event_loop` hover, `pin_install` swap, `relaunch_pinned_player` Model arm) must pass `Some(MediaType::Model)`.
#[allow(clippy::too_many_arguments)] // WHY: each arg is a launch fact passed through; a struct would be a type for one call.
pub(super) fn start_video_playback(
    path: &PathBuf,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    subtitle: Option<usize>,
    kind: Option<MediaType>,
) -> Option<PlayerProcess> {
    start_video_playback_where(
        path, x, y, width, height, start, hold, volume, subtitle, kind, true, false, true,
    )
}

/// Begin the same film for a hover — the launch Explorer's pointer causes (`for_a_hover = true`, `must_not_activate = true`).
///
/// CONTRACT (no foreground taken; measured, not assumed): ffplay's SDL window ignores `STARTUPINFO.wShowWindow` (`SW_SHOWNOACTIVATE` still comes up activated, `GetWindowPlacement().showCmd` = 1) and honours `SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN` in its environment (`start_video_playback_where` sets it when `must_not_activate`). mpv ignores the show style too, so neither ask alone suffices: `--focus-on=never` / `--focus-on-open=no` where the build parses it (`video_launch::the_focus_on_support`, probed once by `video_launch::probe_focus_on_once`), plus `ffplay_window::note_a_player_about_to_show` so the monitor puts `WS_EX_NOACTIVATE` on the player's window the moment it exists, before it is shown.
///
/// CONTRACT: a pin's player gets the same three asks (`start_video_playback` also passes `must_not_activate = true`) — the pin relies on its own window taking the front on a press (`pin_model::pin_take_focus`), never its player's.
#[allow(clippy::too_many_arguments)] // WHY: the launch's facts, passed through unchanged.
pub(super) fn start_hover_video_playback(
    path: &PathBuf,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    subtitle: Option<usize>,
    kind: Option<MediaType>,
) -> Option<PlayerProcess> {
    start_video_playback_where(
        path, x, y, width, height, start, hold, volume, subtitle, kind, true, true, true,
    )
}

/// Begin the same film again on the ordinary top-level road with no host (`allow_the_hover_host = false`, `for_a_hover = true`, `must_not_activate = true`): the one fallback for a hover whose hosted player never drew (`event_loop` video wait -> `the_hover_host_fallback_is_owed`, `hosted && !fell_back && alive`).
#[allow(clippy::too_many_arguments)] // WHY: the launch's facts, passed through unchanged.
pub(super) fn restart_hover_video_without_a_host(
    path: &PathBuf,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    subtitle: Option<usize>,
) -> Option<PlayerProcess> {
    start_video_playback_where(
        path, x, y, width, height, start, hold, volume, subtitle, None, false, true, true,
    )
}

#[allow(clippy::too_many_arguments)] // WHY: each arg is a launch fact passed through; a struct would be a type for one call.
fn start_video_playback_where(
    path: &PathBuf,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    subtitle: Option<usize>,
    kind: Option<MediaType>,
    allow_the_hover_host: bool,
    for_a_hover: bool,
    must_not_activate: bool,
) -> Option<PlayerProcess> {
    let volume = volume.min(100);

    // Which player this file is begun with: asked here, not by callers, because the command line is this function's whole business (`video_hw::video_route`).
    let route = video_route(path);

    // ORDER: bubble placement is computed before either route branch — the same box for all routes (`bubble_players_box`).
    let (x, y) = bubble_players_box(x, y, width);

    // CONTRACT: a model is drawn by f3d's own window, not by either player below: `f3d_player::launch` gets only `(path, (x, y, x+width, y+height), kind, allow_the_hover_host, for_a_hover)`; `must_not_activate` is not passed (f3d is styled by `f3d_player::launch` -> `ffplay_window::note_a_player_about_to_show(pid, for_a_hover)`). GOTCHA: the test is `kind == Some(MediaType::Model)` — `None` does not resolve `current_media_type` here; `pin_playback::restart_pinned_player` passes `None`, so the Model arm of `begin_the_adopted_film_in_the_host` calls `relaunch_pinned_player` with `Some(MediaType::Model)` directly.
    if kind == Some(MediaType::Model) {
        return f3d_player::launch(
            path,
            (x, y, x + width, y + height),
            kind,
            allow_the_hover_host,
            for_a_hover,
        );
    }

    // Soundtrack's measured gain (`audio_engine::normalizing_video` and `volume > 0`): read here because both routes use it. Unmeasured -> `audio_engine::spawn_gain_scan(path)` (a thread of its own; the next hover hears it) and this pass plays as the file holds. Volume 0 asks for nothing, so nothing is measured either.
    let gain = if volume == 0 || !normalizing_video() {
        None
    } else {
        match audio_track::gain(path) {
            // CONTRACT: `Some(1.0)` is a measured result, not absence — played through the `volume=<gain>` filter like any other measured file (`AudioForm::ffplay_filter`).
            Some(gain) => Some(gain),
            None => {
                spawn_gain_scan(path);
                None
            }
        }
    };

    // CONTRACT: the launch trace line (`playback_trace::a_launch`, written by `note_playback_trace!` only when `playback_trace::asked()`, plus the test seam): engine, kind, file, volume, form (`video_launch::AudioForm::word`), pinned flag. Written before any argv is built because it records the decision; what the player did with it is the later `engine truth` line (`playback_trace::watch_the_engine`). Engine names cover every route here: mpv is the branch below, everything reaching the ffplay command is `Engine::Ffplay`; the media engine never enters this function, so there is no third engine.
    note_playback_trace!(
        "{}",
        playback_trace::a_launch(
            if route == VideoRoute::Mpv {
                video_launch::Engine::Mpv
            } else {
                video_launch::Engine::Ffplay
            },
            kind,
            path,
            volume,
            gain,
            pinned(),
        )
    );

    if route == VideoRoute::Mpv {
        let player = start_mpv_video_playback(
            path,
            x,
            y,
            width,
            height,
            start,
            hold,
            volume,
            gain,
            allow_the_hover_host,
            kind,
            for_a_hover,
            must_not_activate,
        )?;

        // CONTRACT: arm the audio guard after the player exists, on either route (`audio_guard::arm` no-ops unless `guarded`: hover ffplay is excluded, and a launch the level silenced (`video_launch::launched_without_audio`, mpv at volume 0) gets nothing). A hover ladder has the in-place rungs only; a pin may be relaunched once (`audio_guard::guarded`).
        audio_guard::arm(
            player.id(),
            path,
            volume,
            gain,
            video_launch::Engine::Mpv,
            for_a_hover,
        );
        return Some(player);
    }

    // ffplay route (an actual player; `codecs::ffplay_program`, hidden command via `engine_processes::hidden_command`).
    let mut cmd = engine_processes::hidden_command(
        codecs::ffplay_program().unwrap_or_else(|| PathBuf::from("ffplay")),
    );

    // CONTRACT: host/picture destination decided before the argv is built. FFmpeg's player has no window-naming switch and SDL cannot embed on Windows, so it makes its own window and the host draws it through the Shell's thumbnail (`pin_film_thumbnail`; same road as mpv, the only road a resize is cheap on). `the_pins_film = pin_film_host::the_pins_film_is_kept_in_its_host(path, kind)` (pin's own window, ffplay route only); `hover_destination` requires `!the_pins_film && allow_the_hover_host && hover_film_host::the_hover_film_is_kept_in_a_host(path)`. A film kept for a host is born at its own probe-clamped size and parked off every display (`left_arg` block below); `-noborder` makes window box == client rect, the rectangle the crop is cut from (`pin_film_thumbnail`).
    let the_pins_film = pin_film_host::the_pins_film_is_kept_in_its_host(path, kind);
    let hover_destination = !the_pins_film
        && allow_the_hover_host
        && hover_film_host::the_hover_film_is_kept_in_a_host(path);
    let hover_host = hover_destination
        .then(|| unsafe {
            hover_film_host::take_up_the_hover_film_host((x, y, x + width, y + height))
        })
        .flatten();
    let kept_for_a_host = the_pins_film || hover_host.is_some();

    // CONTRACT: every FFmpeg launch asks for the composed renderer by name (`the_renderer_a_film_is_begun_with`; WHY Direct3D 9 in the const doc above).
    cmd.env("SDL_RENDER_DRIVER", the_renderer_a_film_is_begun_with());

    // CONTRACT: vsync off on every FFmpeg launch. The composed D3D9 present is a blt into the window surface, not a swap the display waits on, so SDL's `PRESENTVSYNC` would only tie ffplay's loop to the panel blank; film frames pace it here.
    cmd.env("SDL_RENDER_VSYNC", "0");

    // CONTRACT: `must_not_activate` (all three callers pass true: hover, pin, hover fallback) sets `SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN=1`, the only ask ffplay honours: its SDL window ignores `STARTUPINFO.wShowWindow` (`SW_SHOWNOACTIVATE` -> `showCmd` 1, still activated; see `start_hover_video_playback`). Keeps the foreground on the listing/browser the hover came from; a pin's own player gets it too (`pin_lifecycle::give_the_foreground_back_from` returns a foreground a player took).
    if must_not_activate {
        cmd.env("SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN", "1");
    }

    // CONTRACT: no `-hwaccel` on ffplay — deliberate. It names a device, and ffplay brings its Vulkan renderer up whenever the flag is present: every candidate device died of an access violation in the graphics driver with no picture, while the same launch without the flag played in software (measured). Hardware decode is mpv's switch only (`video_hw::video_hw_accel_wanted`).

    // CONTRACT: ffplay's sound spells `video_launch::AudioForm::of(Engine::Ffplay, volume, gain)`: `AudioForm::of` never yields `NoTrack` for ffplay (its track always stays; level 0 goes to the mixer), so the `-an` arm is defensive and unreachable via `of`; the `-af` filter is only the measured gain (`AudioForm::ffplay_filter`, `volume=<gain:.4>`), never the app level, which is set on the player's Windows mixer session (`audio_session::ask_the_mixer`, after spawn below).
    match video_launch::AudioForm::of(video_launch::Engine::Ffplay, volume, gain) {
        video_launch::AudioForm::NoTrack => {
            cmd.arg("-an");
        }
        form => {
            if let Some(volume_filter) = form.ffplay_filter() {
                cmd.args(["-af", &volume_filter]);
            }
        }
    }

    // CONTRACT: geometry and subtitle facts come from the probe cache (`video_probe::cached_video_geometry`) and are never probed here: this runs on the preview thread, which must not wait on the probe's external processes, and the probe that sized a hover has already answered by launch. A file with nothing to measure (`ProbedGeometry::Unmeasurable`/unprobed) gets no filter.
    //
    // WHY the same cached answer holds the sidecar/copies: finding a sidecar is a `read_dir` of the film's folder (`video_launch::sidecar_for`); a walk here would be paid again on every seek, resize, volume change and track change. `video_probe::probe_video_geometry` resolves sidecar and copied-track state once per file version, so the launch reads `sidecar`/`derived` from this one lookup.
    let measured = match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => Some(geometry),
        _ => None,
    };

    // CONTRACT: `the_video_chain` builds the `-vf` chain from the measured geometry; `setsar=1` alone would erase the pixel aspect, so the chain scales to `geometry.width/height` (the displayed shape the box is placed at) then sets `setsar=1`; no crop/square need -> no chain.
    let vf = the_video_chain(measured.as_ref());

    // CONTRACT: subtitles are appended to the same filter chain, never named with `-sst`: `-sst` is inert on this build (stream demuxed, no subtitle filter in the graph), so only the `subtitles` filter (libass) draws. It is appended after the crop so lettering is not cropped (`video_launch::subtitle_filter`).
    //
    // Precedence (`video_launch::subtitle_filter`): present, spellable sidecar > present, spellable copied track chosen by the subtitle-relative index (`subtitle.or(video_subtitles(path).chosen())`) > none (played without subtitles). The film's own stream is never named: it would stream the whole container before a first frame (measured 14 904 ms / 1 423 MB vs 492 ms / 41 MB from a 30 KB `.ass` copy, beyond `VIDEO_START_WAIT_SECS`).
    let streams = video_subtitles(path);
    let sidecar = measured
        .as_ref()
        .and_then(|geometry| geometry.sidecar.as_deref());
    let derived = measured
        .as_ref()
        .and_then(|geometry| geometry.derived.as_ref());
    let subtitles = video_launch::subtitle_filter(sidecar, derived, subtitle.or(streams.chosen()));

    // CONTRACT: ask for a copy of the film's own subtitle tracks here, at the launch — not at the probe — because the pass is a whole-film read that belongs to a film actually being shown. Every launch asks again, so a pass dropped when the user moved on is retried on the next launch (`subtitle_files::request_extraction`).
    subtitle_files::request_extraction(path, measured.as_ref());

    // CONTRACT: record whether this film's latest player draws subtitles (`subtitles.is_some()` on the ffplay launch — a filter was named; ffplay can draw them no other way; mpv launches record `subtitles_wanted()`, see below). A pin adopts a hover's player as it stands, so the take-up asks this (`pin_playback::reload_adopted_subtitles` -> `player_draws_subtitles`) to decide whether a subtitle copy that landed too late needs preloading for the next relaunch; every launch overwrites the film's entry (`note_player_subtitles`).
    note_player_subtitles(path, subtitles.is_some());
    let vf = match (vf, subtitles) {
        (None, None) => None,
        (Some(chain), None) => Some(chain),
        (None, Some(filter)) => Some(filter),
        (Some(chain), Some(filter)) => Some(format!("{chain},{filter}")),
    };

    if let Some(vf) = vf.as_deref() {
        cmd.args(["-vf", vf]);
    }

    // CONTRACT: `-ss` goes AFTER the input path (appended at spawn below): an input-side `-ss` makes the `subtitles` filter draw nothing at all (measured FFmpeg 9.0.2: same frame byte-identical to no `-ss`, while the same `-ss` after the input changes the picture), breaking time-shifted releases whose subtitle track is offset from the picture. Only `start > 0.0` gets `-ss`; a beginning start omits it rather than passing `-ss 0`. A non-zero `start` comes from the pin relaunch road only (`pin_playback::restart_pinned_player`, e.g. a transport-bar seek; hover launches pass 0.0).
    //
    // GOTCHA: ffplay `-loop 0` wraps to the seek, not to 0, whether `-ss` is before or after the input (measured FFmpeg 9.0.2: 8 s clip begun at 6 s repeats its last 2.5 s forever); a seeked player therefore never gets `-loop 0` and its loop is this app's (`video_launch::loop_is_ours`, `video_hw::video_loop_tick`).
    let seeked = start > 0.0;

    // CONTRACT: launch-time config read (`pin_video_loops`: pinned on this path -> `pin_mode_video_end_of_file == Loop`, else `video_loop`). A running ffplay keeps the `-loop 0` it was born with; a pinned film's end-of-file answer is asked live at each end (`video_hw::video_loop_action`, `video_retire::loop_ended_pinned_player`).
    let loop_ = pin_video_loops(path);

    // ORDER: `-loop 0` only when `!video_launch::loop_is_ours(seeked) && loop_`. At a 0 s start without `-loop 0`, ffplay exits at EOF (a hover with `video_loop` off plays once and its player exits); with `-loop 0` it never reaches EOF, so a hover preview does not close itself at the last frame. A non-looping pin film plays its pass once, and its exit is what `video_retire::loop_ended_pinned_player` answers (pass begun again, next file, or nothing, per `pin_mode_video_end_of_file`).
    if !video_launch::loop_is_ours(seeked) && loop_ {
        cmd.args(["-loop", "0"]);
    }

    // CONTRACT: the `subtitle` index is subtitle-relative (0-based among subtitle streams only; `SubtitleStreams`, `src/ui/preview_window/media_types.rs`) and was threaded into `video_launch::subtitle_filter` above, where it picks the copied file from `derived.tracks` (a sidecar ignores it; copies are whole files — no `si=` is emitted, and `-sst` is inert on this build). The pin, not the player (which reports nothing back), remembers the choice in `pin_model::PinTransport::subtitle`; non-mpv stepping wraps via `pin_model::next_subtitle`, mpv cycles over its pipe (`mpv_ipc::cycle_subtitles`).

    // CONTRACT: `pin_film_thumbnail::the_box_a_source_is_born_at(path, kept_for_a_host, (x, y, width.max(1), height.max(1)))` — kept for a host: probe-measured film size clamped by the same `pin_film_thumbnail::the_one_placement` that later places the source, so the source is never resized under the Shell after its first frame; drawn over the preview: the preview's box. `start_mpv_video_playback` asks the same function, so both engines are born at the same box and cannot drift from the placement.
    let (asked_width, asked_height) = pin_film_thumbnail::the_box_a_source_is_born_at(
        path,
        kept_for_a_host,
        (x, y, width.max(1), height.max(1)),
    );
    let width_arg = asked_width.to_string();
    let height_arg = asked_height.to_string();
    // INVARIANT: a film kept for a host is born at its own (probe-clamped) size and parked off every display — `pin_film_thumbnail::the_source_launch_origin((x, y))` returns `(OFF_THE_SCREEN, OFF_THE_SCREEN)` (-32000,-32000) — until the adoption pass posts its one placement to the box `the_one_placement` names (`pin_film_thumbnail::adopt_the_source` -> `place_the_source`); draw readiness gates the thumbnail swap/host show separately (`hand_the_picture_over`, `the_picture_is_composed_in`). Parking changes position only.
    //
    // WHY position, not style: ffplay shows its own window as soon as it configured output (measured 250–340 ms into a launch, at the film's own size whatever was asked); `STARTUPINFO` `SW_HIDE` is ignored by SDL, and `WS_EX_LAYERED` alpha 1 on a never-shown window is taken and reads back as nothing (full opacity). An on-display birth would flash the window before adoption. The box's only clamp is the work area at the box centre (`the_largest_source_box_at`); the film is not shrunk, so the picture is never pixelated (`pin_film_thumbnail::the_box_a_source_is_born_at`).
    let (left_arg, top_arg) = if kept_for_a_host {
        let (parked_x, parked_y) = pin_film_thumbnail::the_source_launch_origin((x, y));
        (parked_x.to_string(), parked_y.to_string())
    } else {
        (x.to_string(), y.to_string())
    };
    // CONTRACT: one decision (`drain_the_pipe = traced || guarded`) selects the stderr level and whether stderr is piped; only a launch that keeps a line is piped, and every piped stream gets its drain thread below (`player_logs::drain_a_players_errors`; a full pipe blocks the player). `traced = playback_trace::asked()` -> `-nostats -loglevel verbose`; guard-only (`audio_guard::guarded(Engine::Ffplay, for_a_hover, volume)` — pin ffplay only; hover ffplay is never guard-backed) -> `-loglevel warning`; otherwise `-loglevel quiet` + `Stdio::null()`, no thread.
    //
    // WHY levels: SDL's endpoint refusal and FFmpeg's failed audio init are `verbose` lines (`audio_guard::AUDIO_FAILURES` matches them; ffplay has no pipe, so a line on stderr is the only cure read). Guard-only keeps `warning`: warning/error lines end in `\n` and the status line is `info` (measured: one stray `\r` and no status at all); an untraced pin ffplay keeps `warning`, while an ordinary hover keeps `quiet` + null stream.
    //
    // GOTCHA: `verbose` turns on ffplay's status line — one `\r`-updated stream with no `\n`. `player_logs::lines_of` keeps one line up to `LONGEST_LINE` (512 B) and drops an over-long line whole at its `\n`, so the status line fills the buffer and swallows every later line until a `\n`, the device sentence included (measured ffplay 9.0.2, 2 s test pattern: 57 lone `\r` at verbose, 56 at info, none with `-nostats`). `-stats` is an ffplay boolean, so `-nostats` turns the status line off without touching the level (`video_launch::mpv_args` widens `--msg-level` the same way on the other route).
    //
    // GOTCHA: `engine_processes::hidden_command` sets `CREATE_NO_WINDOW`, so the redirected stream is a pipe, never a console.
    let traced = playback_trace::asked();
    let guarded = audio_guard::guarded(video_launch::Engine::Ffplay, for_a_hover, volume);
    // INVARIANT: `drain_the_pipe` is the single answer for piping stderr and starting its drain thread (the level and `-nostats` are the same `(traced, guarded)` decision's third half above) — never pipe or spawn a thread for a launch that is not `drain_the_pipe`.
    let drain_the_pipe = traced || guarded;
    let level: &[&str] = match (traced, guarded) {
        (true, _) => &["-nostats", "-loglevel", "verbose"],
        (false, true) => &["-loglevel", "warning"],
        (false, false) => &["-loglevel", "quiet"],
    };
    let cmd = cmd.args([
        "-err_detect",
        "ignore_err",
        "-fflags",
        "+genpts+discardcorrupt+igndts",
        "-framedrop",
        "-noborder",
    ]);
    let child = cmd
        .args([
            "-left",
            &left_arg,
            "-top",
            &top_arg,
            "-x",
            &width_arg,
            "-y",
            &height_arg,
            "-autoexit",
        ])
        .args(level)
        .arg(path)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        // INVARIANT: stderr is piped iff `drain_the_pipe`; the matching drain thread starts below (`player_logs::drain_a_players_errors`).
        .stderr(if drain_the_pipe {
            player_logs::a_stream_to_drain()
        } else {
            Stdio::null()
        });

    // ORDER: `-ss` is appended after the input path (a pre-input `-ss` makes the `subtitles` filter draw nothing; see the note at `let seeked` above), and only for `start > 0.0` (never `-ss 0`).
    let mut child = match (start > 0.0).then(|| format!("{start:.3}")) {
        Some(second) => spawn_player(child.args(["-ss", &second])),
        None => spawn_player(child),
    };

    // ORDER: start the stderr drain BEFORE the player is booked in below, so a line written in the first millisecond lands in a pipe that already has its reader (a full pipe blocks ffplay). `player_logs::drain_a_players_errors` ends at pipe EOF = player exit, forwards lines to `playback_trace::a_players_line` (stream tag `"ffplay stderr"`) and `audio_guard::a_players_line`, then calls `audio_guard::a_player_ended(pid)` — same contract as the mpv log drain. Only when `drain_the_pipe`: a launch with no pipe starts no thread.
    if let Some(ref mut player) = child {
        if drain_the_pipe {
            if let Some(stream) = player.take_error_stream() {
                player_logs::drain_a_players_errors(stream, player.id());
            }
        }
        audio_guard::arm(
            player.id(),
            path,
            volume,
            // CONTRACT: `gain` is the measured loudness gain that went into ffplay's `-af volume=<gain>` filter (`video_launch::AudioForm::ffplay_filter`); the app level went to the mixer session, not to the player. `audio_guard::arm` builds its `AudioForm::of(engine, volume, gain).word(engine)` from the same pair as the launch line.
            gain,
            video_launch::Engine::Ffplay,
            for_a_hover,
        );
        // CONTRACT: queue the app level (percent 0..=100) for the Windows mixer session of this pid (`audio_session::ask_the_mixer` -> `mixer-level` thread; non-blocking, last request wins). FFmpeg's player takes no level in argv and runs at its own 100% (only measured `gain` goes in `-af`).
        audio_session::ask_the_mixer(player.id(), volume);
        // CONTRACT: traced only (`playback_trace::asked()`) — `audio_session::watch_the_mixer` otherwise no-ops (no thread, no COM apartment, no mixer walk). Traced: the `playback-mixer` thread writes one session line (presence, identity, state, mixer/channel hands, endpoint; `audio_session`). Same evidence is recorded for ffplay and mpv so an engine A/B is readable.
        audio_session::watch_the_mixer(player.id());
    }

    // CONTRACT: after spawn, `note_player_started` books the player: `set_noactivate_for_process` -> `note_player_process` records `VIDEO_PID` + this image (a later kill verifies the pid's image matches, `ffplay_window::terminate_player_pid`) and tries `WS_EX_NOACTIVATE` immediately (10 yields), then wakes the monitor that keeps re-asserting it; `engine_processes::record_player` persists it as `Kind::Player` for the next run's reaper (never tier sweeps); the loop record/clock is written iff `loop_is_ours(seeked)`.
    if let Some(ref player) = child {
        if must_not_activate {
            note_pin_trace!(
                "spawn no-activate ffplay pid {} road {}",
                player.id(),
                if for_a_hover { "hover" } else { "pin" },
            );
        }
        // INVARIANT: record this pid (and file) as the host's player BEFORE the player has a window to adopt, so adoption and the first-frame wait target this player and not an older film's (`pin_film_host::note_hosted_player` / `hover_film_host::note_hover_film_host_player`; `ffplay_window::host_for_a_hosted_player`). The pin record is written even when the host does not exist yet: what the host will draw is a fact of the launch, not of window arrival order. `note_hosted_player` resets the host's `presented_pid` latch and clears `VIDEO_HWND` (a hosted player publishes no desktop window).
        if the_pins_film {
            pin_film_host::note_hosted_player(player.id(), Some(path));
        } else if hover_host.is_some() {
            hover_film_host::note_hover_film_host_player(player.id(), path);
        }
        note_player_started(
            player_image(VideoRoute::Ffplay),
            path,
            player,
            (x, y, x + width, y + height),
            start,
            video_launch::loop_is_ours(seeked),
        );
    }

    child
}

/// Begin an mpv video in a window of its own over the preview box (`video_launch::mpv_args` owns the flags).
///
/// CONTRACT: ffplay's launch shape (spawn, book in, window found by pid and styled, process recorded) with mpv's two facts: `--keep-open=yes --keep-open-pause=no` — mpv stops on its last frame instead of exiting, so its loop is always this app's (`note_player_started(..., our_loop = true)`: `video_hw::video_loop_tick` wraps over the IPC pipe with `mpv_ipc::seek_absolute`, and `video_retire::loop_ended_pinned_player` reads pass ends off the app clock) — and the flags/options in `video_launch::mpv_args`. Unlike an ffplay hover begun at 0 (loops via FFmpeg's own `-loop 0`), an mpv hover is wrapped by the tick too. A hover may be served by the warm `mpv_resident` instead of spawning (see residency below).
#[allow(clippy::too_many_arguments)] // WHY: each arg is a launch fact passed through; a struct would be a type for one call.
fn start_mpv_video_playback(
    path: &Path,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    gain: Option<f64>,
    allow_the_hover_host: bool,
    kind: Option<MediaType>,
    for_a_hover: bool,
    must_not_activate: bool,
) -> Option<PlayerProcess> {
    // CONTRACT: read switches once at launch; a running player keeps the answer it was begun with — the picked mpv (`CONFIG.mpv_path`), `video_hw::video_hw_accel_wanted()`, `video_probe::subtitles_wanted()` (same rule as the ffplay route's launch reads).
    let chosen = CONFIG
        .lock()
        .map(|config| config.mpv_path.clone())
        .unwrap_or_default();
    let program = video_hw::mpv_program(&chosen, &codecs::mpv_installs())?;

    // CONTRACT: pipe name built before the process exists (`mpv_ipc::next_pipe_name`: app pid + counter, unique per launch), bound to the pid by `mpv_ipc::remember_pipe` below, and dropped on kill/relaunch by `mpv_ipc::forget_pipe` (`kill_player_process`, `pin_playback::restart_pinned_player`).
    let ipc = mpv_ipc::next_pipe_name();

    // CONTRACT: `the_pins_film = pin_film_host::the_film_is_shown_in_a_host(path, kind)`; a pinned mpv film draws in the player's own window and the pin's host shows it through a DWM thumbnail (`pin_film_thumbnail`); a hover's is a hover host where kept, else a top-level mpv window over the preview box. No window of this app's is handed to mpv — `--wid` is not in `video_launch::mpv_args`.
    let the_pins_film = pin_film_host::the_film_is_shown_in_a_host(path, kind);
    // WHY hover host for mpv too: a hover's film is a thumbnail of its own, so pinning it promotes the same host/player (`pin_film_host::take_up_the_pin_film_host`, `pin_playback::adopt_the_hovered_film_in_the_host`) and re-crops the same picture into the pin's box — no second player over a frozen frame. The host is a DWM-thumbnail destination, not a parent the player draws in (`hover_film_host`, `pin_film_thumbnail`).
    let hover_destination = allow_the_hover_host
        && !the_pins_film
        && hover_film_host::the_hover_film_is_kept_in_a_host(path);
    let behind_the_host = hover_destination || the_pins_film;

    // CONTRACT: `pin_film_thumbnail::the_box_a_source_is_born_at(path, behind_the_host, (x, y, width, height))` — hosted: probe-measured size clamped by `the_one_placement` (the placement asks the same box, so no resize under the Shell); top-level: preview box, no thumbnail placement. Uses the probe's cached size, not mpv's `video-params`: mpv answers only after opening the file, by which time its window is already drawing (`the_box_a_source_is_born_at`; the ffplay road shares the rule).
    let (born_width, born_height) = pin_film_thumbnail::the_box_a_source_is_born_at(
        path,
        behind_the_host,
        (x, y, width, height),
    );

    // UNIT: mpv creates its window on the primary display (`CW_USEDEFAULT` + `--geometry` applied on the primary's scale), then Windows rescales it by `display_dpi/primary_dpi` when it lands on a display of another scale (`WM_DPICHANGED`, taken verbatim by mpv; `video_launch::mpv_box_size`). The asked size is therefore in primary units: `mpv_box_size(born_w, born_h, dpi_at(x, y), dpi_at(0, 0))` (per axis × primary/display, rounded, min 1; equal DPI unchanged). `(0, 0)` is the primary corner; the primary is where a player's window is created whatever box the film is watched in. The box below (`note_player_started`'s `content` and the tick's `ensure_video_window_topmost`) stays in screen pixels — only `--geometry` is in the other scale.
    let (asked_width, asked_height) =
        video_launch::mpv_box_size(born_width, born_height, dpi_at(x, y), dpi_at(0, 0));
    // INVARIANT: a hosted source launches parked off every display — `pin_film_thumbnail::the_source_launch_origin((x, y))` returns `(OFF_THE_SCREEN, OFF_THE_SCREEN)` (-32000,-32000) and ignores `at` — until the adoption pass posts its one placement (`the_one_placement` at the same born size; `pin_film_thumbnail::adopt_the_source`). WHY: mpv shows its own window as soon as it has opened the file, before this app finds and adopts it; an on-display birth would flash an unadopted window at the box (e.g. over the hover's frozen frame on take-up, `pin_playback::begin_the_pinned_film_at_the_hovers_frame`). A top-level (not hosted) launch uses `(x, y)`.
    let (launch_x, launch_y) = if behind_the_host {
        pin_film_thumbnail::the_source_launch_origin((x, y))
    } else {
        (x, y)
    };
    // CONTRACT: flip model chosen per launch and only on the thumbnail road: `invisible = behind_the_host && pin_film_thumbnail::the_source_is_invisible()` (`RHP_THUMBNAIL_INVISIBLE`), `asked_flip = behind_the_host && video_launch::the_thumbnail_flip_knob()` (`RHP_THUMBNAIL_FLIP=1` exactly), `thumbnail_flip = video_launch::the_thumbnail_swapchain_flip(asked_flip, invisible) = asked && !invisible`. A layered (invisible) source cannot have a DXGI flip swapchain, so it always gets bitblt (`--d3d11-flip=no`); the overruled case traces `RHP_THUMBNAIL_FLIP was ignored`. Hosted launches trace `thumbnail source launched flip {} invisible {}` so an A/B is readable; the resident always passes flip=false (`mpv_resident`).
    let invisible = behind_the_host && pin_film_thumbnail::the_source_is_invisible();
    let asked_flip = behind_the_host && video_launch::the_thumbnail_flip_knob();
    let thumbnail_flip = video_launch::the_thumbnail_swapchain_flip(asked_flip, invisible);
    if behind_the_host {
        note_pin_trace!(
            "thumbnail source launched flip {} invisible {}",
            thumbnail_flip as u8,
            invisible as u8
        );
    }
    if asked_flip && !thumbnail_flip {
        note_pin_trace!(
            "RHP_THUMBNAIL_FLIP was ignored: a layered window has no flip-model swapchain, so this              player is the bitblt one"
        );
    }
    // NOTE: take up/place the hover host (reused if alive, created off screen otherwise) at the hover box; it stays hidden until the Shell composes a picture (`hover_film_host::take_up_the_hover_film_host`, `hover_film_host::the_hover_picture_is_ready`). A DWM-thumbnail destination, not a parent.
    let hover_host = hover_destination
        .then(|| unsafe {
            hover_film_host::take_up_the_hover_film_host((x, y, x + width, y + height))
        })
        .flatten();

    // CONTRACT: a hover (`for_a_hover && !hold && start == 0.0`) is served by the warm `mpv_resident` when usable (`mpv_resident::serve`: `loadfile` down the already-held pipe, sets volume/unpause, waits for a decoded frame; `None` falls back to a cold player). Served returns `PlayerProcess::Served`; this block books it (`note_player_started`) and returns, so no argv/command/spawn below runs. Pins never use the resident (`mpv_resident::the_resident_may_serve(pinned())`).
    //
    // GOTCHA: a served hover is not loudness-normalised: `gain` is a launch flag (`--af=lavfi=[volume=…]`, `video_launch::mpv_args`) and the resident began before this file was known; `serve` takes no gain. shortcut: level is the file's own until gain can be asked per file over the pipe; upgrade when it can.
    if for_a_hover && !hold && start == 0.0 {
        if let Some(served) =
            mpv_resident::serve(path, volume, behind_the_host, (x, y, width, height))
        {
            let pid = served.player.id();
            if hover_host.is_some() {
                hover_film_host::note_hover_film_host_player(pid, path);
            }
            if pinned() && !pin_holds_the_front() {
                let _ = mpv_ipc::set_ontop(pid, false);
            }
            note_player_subtitles(path, subtitles_wanted());
            note_player_started(
                MPV_IMAGE_NAME,
                path,
                &served.player,
                (x, y, x + width, y + height),
                start,
                true,
            );
            // CONTRACT: the level was asked per file in `mpv_resident::serve` (`mpv_ipc::set_volume`; a resident launched `--aid=no` at volume 0 gets `aid auto` back when level > 0). `playback_trace::watch_the_engine(pid, volume)` no-ops unless `asked()`; traced, it starts `audio_session::watch_the_mixer(pid)` and the `playback-engine` thread that writes one `engine truth` line (what the player did with the sound; the launch line recorded only the ask). The guard is armed by the caller (`start_video_playback_where` -> `audio_guard::arm`) after this returns; a serve re-arms the same pid as a new episode with its own ladder (`audio_guard::arm`).
            playback_trace::watch_the_engine(pid, volume);
            return Some(served.player);
        }
    }

    // CONTRACT: `must_not_activate` (all three `start_video_playback_where` callers pass true — hover, pin, hover fallback) appends `video_launch::hover_focus_switch(video_launch::the_focus_on_support())` when the installed mpv parses `--focus-on=never` or the older `--focus-on-open=no` (probed once at preview-window start, `video_launch::probe_focus_on_once`; an unanswered probe is `Neither` and appends nothing; `video_launch::the_focus_on_support` and `hover_focus_switch` are the whole of what the launch reads). Not hover-only despite the name: a pin's player must not activate either — the front a pin takes is its own window's, on a press (`pin_lifecycle::give_the_foreground_back_from`, `pin_lifecycle::a_hand_back_goes_to`).
    //
    // CONTRACT: an untraced launch is byte-for-byte the pre-trace argv: `--terminal=yes` + `--msg-level=all=warn,ao=v,audio=v` are added inside `video_launch::mpv_args` only when `traced`; streams are null and no thread starts. Traced: stdout is piped to `player_logs::drain_a_player_log` below.
    let traced = playback_trace::asked();
    let mut args = video_launch::mpv_args(
        path,
        launch_x,
        launch_y,
        asked_width,
        asked_height,
        start,
        hold,
        volume,
        gain,
        video_hw_accel_wanted(),
        subtitles_wanted(),
        video_launch::mpv_input_conf(),
        &ipc,
        thumbnail_flip,
        !behind_the_host,
        traced,
    );
    if must_not_activate {
        if let Some(switch) = video_launch::hover_focus_switch(video_launch::the_focus_on_support())
        {
            args.push(switch.to_string());
        }
    }

    // INVARIANT: the trace level is written once, in `video_launch::mpv_args` (`--terminal=yes` + `--msg-level=all=warn,ao=v,audio=v`; `ao`/`audio` widened because refused/retried audio outputs are logged only there) — never append a second `--msg-level` here. Untraced launches get neither flag.

    let mut command = engine_processes::hidden_command(program);
    command
        .args(args)
        .stdin(Stdio::null())
        // CONTRACT: `traced` only: stdout piped and drained by `player_logs::drain_a_player_log` below (`--terminal=yes` puts mpv's log on stdout on Windows, `player_logs` GOTCHA); a reader must exist from spawn (a full pipe blocks the player). Untraced: `Stdio::null()`, no thread.
        .stdout(if traced {
            player_logs::a_stream_to_drain()
        } else {
            Stdio::null()
        })
        .stderr(Stdio::null());

    // INVARIANT: a film step on a non-Always-On-Top pin holds the topmost band while the incoming player opens its file: the outgoing picture stays the picture until the incoming source draws, and a program raised in that gap would cover the swap. Taken only when `the_pins_film && !pin_always_on_top() && (pin_film_host::the_host_is_drawing() || pin_film_host::the_cover_stands())` — a pin's first film (no standing picture) and an Always-On-Top pin's band take none. `pin_lifecycle::hold_the_band_for_the_step` sets `PIN_STEP_BAND_HELD` + `PIN_STEP_BAND_SINCE`; released by `pin_film_thumbnail::adopt_the_source` (source took over), a failed spawn below, host teardown, or `pin_lifecycle::settle_the_step_band_hold` after `VIDEO_START_WAIT_SECS`.
    if the_pins_film
        && !pin_always_on_top()
        && (pin_film_host::the_host_is_drawing() || pin_film_host::the_cover_stands())
    {
        unsafe { pin_lifecycle::hold_the_band_for_the_step() };
    }

    let mut child = match spawn_player(&mut command) {
        Some(child) => child,
        None => {
            // A failed spawn takes no picture over: release the step hold (`pin_lifecycle::give_the_step_band_back` no-ops if none was taken) and return None.
            if the_pins_film {
                unsafe { pin_lifecycle::give_the_step_band_back() };
            }
            return None;
        }
    };
    // CONTRACT: `must_not_activate` (hover, pin, fallback) also calls `ffplay_window::note_a_player_about_to_show(pid, for_a_hover)` so the eager monitor pass puts `WS_EX_NOACTIVATE` on the player's window before it is shown (within `PLAYER_BEFORE_THE_SHOW_WAIT`, 2000 ms): `--focus-on=never` stops mpv *choosing* to focus, but the show itself still activates a window without the ex-style. A pin's player is noted too — same window, whichever road began it.
    if must_not_activate {
        ffplay_window::note_a_player_about_to_show(child.id(), for_a_hover);
    }

    // INVARIANT: record this pid (and file) as the host's player BEFORE it has a window in there, so adoption and the film's first-frame wait target this player's own source window and not the previous film's (`pin_film_host::note_hosted_player` / `hover_film_host::note_hover_film_host_player`; `ffplay_window::host_for_a_hosted_player`). `pin_film_host::note_hosted_player` also resets the host's `presented_pid` latch and clears `VIDEO_HWND` (a hosted player publishes no desktop window).
    if the_pins_film {
        pin_film_host::note_hosted_player(child.id(), Some(path));
    } else if hover_host.is_some() {
        hover_film_host::note_hover_film_host_player(child.id(), path);
    }
    // CONTRACT: bind pid -> pipe + `audio_off = video_launch::mpv_launched_without_audio(volume)` in the single `mpv_ipc` slot (`mpv_ipc::remember_pipe`); later `mpv_ipc::set_volume(pid, level)` asks `aid auto` back only when `audio_off`. `mpv_ipc::forget_pipe` clears the slot on kill/relaunch.
    mpv_ipc::remember_pipe(
        child.id(),
        &ipc,
        video_launch::mpv_launched_without_audio(volume),
    );

    // CONTRACT: `traced` only: drain the player's stdout on a `player-log` thread (`player_logs::drain_a_player_log`; ends at pipe EOF = player exit, forwards lines to `playback_trace::a_players_line` (stream tag `"mpv log"`), then `audio_guard::a_player_ended(pid)`). An untraced launch has no pipe and starts no thread; a piped stream must be read from spawn.
    if traced {
        if let Some(stream) = child.take_log_stream() {
            player_logs::drain_a_player_log(stream, child.id());
        }
    }

    // CONTRACT: `playback_trace::watch_the_engine(pid, volume)` no-ops unless `asked()` (no thread, no pipe read); otherwise it starts `audio_session::watch_the_mixer(pid)` and a `playback-engine` thread that waits `ENGINE_SETTING_UP` (350 ms; mpv's IPC pipe is created 40–211 ms after spawn) and asks up to `ENGINE_ASKS` (4, 300 ms apart) for the six audio properties, writing one `engine truth` line. The launch line records the ask; this records what the player got (`playback_trace`).
    playback_trace::watch_the_engine(child.id(), volume);

    // CONTRACT: `mpv_args` gets `ontop = !behind_the_host` (a top-level hover or pin launch); after spawn, `pinned() && !pin_holds_the_front()` asks `mpv_ipc::set_ontop(pid, false)` so a pin in the ordinary band (`pin_holds_the_front` = `pinned && (pin_always_on_top || PIN_FOLLOWING_BAND)`) does not leave a topmost film covering other programs. One argv for both roads; the pipe is already bound (`mpv_ipc::remember_pipe` above). A hosted launch had no `--ontop`; `settle_pinned_mpv_ontop` re-asks when the front changes.
    if pinned() && !pin_holds_the_front() {
        let _ = mpv_ipc::set_ontop(child.id(), false);
    }

    // CONTRACT: mpv picks its own tracks, so the honest record is `video_probe::subtitles_wanted()` (the switch that chose `--sub-auto=fuzzy` vs `--sid=no --sub-auto=no` in `video_launch::mpv_args`); ffplay records `subtitles.is_some()` (whether a filter was named — nothing else there can draw a subtitle). `pin_playback::reload_adopted_subtitles` -> `player_draws_subtitles` reads this for a pin that adopted a hover's player before a subtitle copy landed.
    note_player_subtitles(path, subtitles_wanted());

    note_player_started(
        MPV_IMAGE_NAME,
        path,
        &child,
        (x, y, x + width, y + height),
        start,
        // CONTRACT: `our_loop = true` for every mpv launch (hover and pin): `--keep-open=yes --keep-open-pause=no` means mpv stops on its last frame instead of exiting, so the loop is always this app's — `video_hw::video_loop_tick` wraps by `mpv_ipc::seek_absolute`, `video_retire::loop_ended_pinned_player` reads pass ends off the app clock. The record must also exist for a hover: a pin adopts a hover's mpv player without a relaunch, and the tick asks end-of-file live (`loops` = `pin_video_loops(film) || pin_video_pauses_at_the_top(film)`; `video_hw::video_loop_action`).
        true,
    );

    Some(child)
}

/// Book in a player this app has just begun (ffplay, mpv, the resident, f3d — whichever engine).
///
/// CONTRACT: one function for the shared facts: `set_noactivate_for_process(pid, image)` -> `note_player_process` records `VIDEO_PID` + image (a later kill verifies the process image before ending it, `ffplay_window::terminate_player_pid` / `process_image_matches`) and tries `WS_EX_NOACTIVATE` now, then wakes the monitor that keeps re-asserting it; `engine_processes::record_player(image, pid)` persists it as `Kind::Player` for the next run's reaper — a player is ended by its hover ending, never by a tier sweep; and the loop clock: `video_hw::note_video_loop(pid, path, content, start, video_duration(path))` iff `our_loop`, else `video_hw::forget_video_loop(pid)`.
///
/// CONTRACT: `our_loop` is whether this player's loop is this app's to give, NOT whether it is going round. End-of-file is asked live at the tick (`video_hw::video_loop_action`, `video_retire::loop_ended_pinned_player`), which lets a film begun for a hover be looped or stopped by the pin it becomes: mpv is begun once and kept; ffplay is booked `our_loop = video_launch::loop_is_ours(seeked)` alone (a 0 s launch may wrap by its own `-loop 0`, chosen at launch from `pin_video_loops`; `video_loop_action` answers the tick's live loop ask), so any seeked ffplay launch is clocked here.
///
/// UNIT: clock `from` = file second the player was told to begin at (`start`), `at` = booking instant; the pass clock is rebased to window-up by `video_hw::rebase_video_loop_clock` on `PlayerWait::Arrived`, because the header is read before the window exists (a large film can take most of a second) and a clock left at spawn would read the pass ending early. `content` is the box (`ScreenRegion`, screen pixels) a relaunch rewind places the replacement's window at — the film is not drawn into a surface of this app's (`video_hw::video_loop_action`).
///
/// CONTRACT: a model (f3d) is booked through here too with `our_loop = false`, `start = 0.0`: a still scene, so window + image name + process record are all the viewer owes the rest of the app (`f3d_player`).
pub(super) fn note_player_started(
    image: &'static str,
    path: &Path,
    player: &PlayerProcess,
    content: ScreenRegion,
    start: f64,
    our_loop: bool,
) {
    let pid = player.id();
    set_noactivate_for_process(pid, image);
    engine_processes::record_player(image, pid);

    if our_loop {
        note_video_loop(pid, path, content, start, video_duration(path));
    } else {
        forget_video_loop(pid);
    }
}

/// External-player hover (ffplay/mpv/f3d) whose player has been spawned but whose window is not up yet.
///
/// CONTRACT: the player draws in its own window, so the waiting spinner at the pointer (`paint::show_loading_spinner`, installed into `CURRENT_MEDIA` at `PendingLoad.spinner_pos`; zero-delay `PendingLoad` in `event_loop`) stands in until the player's window arrives (`player_wait`). `media` is the hover's `MediaData` for the file (dark-gray placeholder frame from `load_video_thumbnail`, or `load_dispatch::load_model_preview` for a model; the player does not draw into it), held here instead of in `CURRENT_MEDIA` so the spinner frame is what the preview window shows until the arrival arm installs `start.media`, rebases the loop clock and hides the window (`event_loop`).
pub(super) struct VideoStart {
    /// The hover's `MediaData` for the file (placeholder frame; an external player draws its own window), with `video_process` attached; installed into `CURRENT_MEDIA` on arrival (`event_loop`).
    pub(super) media: MediaData,
    pub(super) path: PathBuf,
    pub(super) pid: u32,
    pub(super) started: Instant,
    /// True when the player was begun into the hover's film host (`hover_film_host::the_hover_player_was_begun_in_the_host`): `window_up` is then `hover_film_host::the_hover_picture_is_ready`, and arrival reveals the host before the preview window hides (`event_loop`; `hover_film_host`).
    pub(super) hosted: bool,
    /// Whether the single top-level fallback relaunch (`video_playback::restart_hover_video_without_a_host`) was already spent for this hover; the fallback `VideoStart` sets `true` and `hosted: false`, and a second abandonment ends the hover (`the_hover_host_fallback_is_owed`, `event_loop`).
    pub(super) fell_back: bool,
}

/// Held-back native-video preview (`MediaType::NativeVideo`): the load landed with only the placeholder frame, so the hover's window is not painted or shown until the engine's first frame arrives (or the wait goes stale).
///
/// WHY: opening the window on the placeholder is the backdrop flash at hover start, and it cannot be drawn round — the engine surface is zeros until `MF_MEDIA_ENGINE_EVENT_FIRSTFRAMEREADY`, so a frame read early and forced opaque is an opaque black rectangle (`video_player::Session::copy_into` returns `Take::Nothing` until `first_frame`; `MediaData::take_native_video_frame` forces `opaque = true` only when the engine reported a frame; `tick::media_holds_a_frame` is the gate). the engine is asked to play rather than made to: `Session`'s `Load` returns before the engine has read the header (`Play` only starts it), so the load carries `load_video_thumbnail`'s dark-gray placeholder and the first frame arrives on a tick of its own. `event_loop` installs `CURRENT_MEDIA` and, when `native_video && !video_frame_in_hand`, records a `FirstFrameWait` instead of painting/showing; `first_frame_lands` answers the reveal tick.
#[derive(Clone, Copy)]
pub(super) struct FirstFrameWait {
    /// Preview generation (`current_generation` in the preview loop) that held the preview back; a newer hover bumps it and installs its own media, so this wait must not reveal that one (`first_frame_lands`).
    pub(super) generation: u64,
    /// `HIDDEN_EPOCH` count at install (`PendingLoad::hide_epoch`; `tick::hidden_epoch`): if it moved since, a hide dismissed the hover and no window is put up (`tick::a_hide_moved_the_epoch`, `first_frame_lands`).
    pub(super) epoch: u64,
    /// Layout position `(x, y)` the hover laid the preview out at (`PendingLoad::pos_x`/`pos_y`), where `paint::render_layered_preview_at` paints the first frame on reveal; while the wait stands the window still holds the wait's own rect (spinner box at the pointer, or the previous hover's frame).
    pub(super) pos: (i32, i32),
}

/// Where the reveal paint puts a held-back native video's first frame: `Some(wait.pos)` iff `wait.generation == generation && wait.epoch == epoch && !pinned && frame_in_hand`, else `None`.
///
/// CONTRACT: the tick the first frame lands on is the only tick with two painters on the same frame — the tick's own `needs_repaint` (a frame was taken) and the reveal's. The reveal is kept: `event_loop` suppresses the tick paint when this returns `Some` (`tick::the_pin_owes_a_paint`) and its reveal arm paints `paint::render_layered_preview_at(hwnd, wait.pos.0, wait.pos.1)`. WHY the reveal owns it: it paints at the hover's layout box; while the wait stood, the window still had the wait's own rect (spinner box at the pointer, or the previous hover's frame), so a paint at the window's own rectangle would be at neither place. (A duplicate compose is wasted work besides: a 4K BGRA frame is ~33 MB, copied twice once per hover.)
///
/// The four refusals: `generation` moved (a newer hover installed its media — this wait must not reveal it), `epoch` moved (pointer left the file; `HIDDEN_EPOCH`), `pinned` (the window is the pin's now; the tick's own paint handles it), `!frame_in_hand` (wait continues). Other paint triggers (move/resize, another preview, surface rebuilt) still set `needs_repaint` and do not pass through this question.
pub(super) fn first_frame_lands(
    wait: &FirstFrameWait,
    generation: u64,
    epoch: u64,
    pinned: bool,
    frame_in_hand: bool,
) -> Option<(i32, i32)> {
    (wait.generation == generation && wait.epoch == epoch && !pinned && frame_in_hand)
        .then_some(wait.pos)
}

/// How long a player (or hosted picture / swap handover) is given to get its picture up before the wait is abandoned. UNIT: seconds (10); shared by `player_wait`, `player_swap_wait`, `pin_film_thumbnail` handover, `pin_lifecycle::settle_the_step_band_hold`, `f3d_player::MODEL_START_WAIT`.
pub(super) const VIDEO_START_WAIT_SECS: u64 = 10;

/// Whether an abandoned hosted hover player gets the one top-level relaunch instead of being ended: `hosted && !fell_back && alive` (pure).
///
/// CONTRACT: `alive` is process liveness; the caller (`event_loop`'s `PlayerWait::Abandoned` arm, gated on `current`) reaches here only after `player_wait` returned `Abandoned` for a live player whose hosted picture never became ready by `VIDEO_START_WAIT_SECS`. On `true`: `stop_video_playback`, then `restart_hover_video_without_a_host` (launch with no host), with the new `VideoStart { hosted: false, fell_back: true }`; a second failure ends the hover.
pub(super) fn the_hover_host_fallback_is_owed(hosted: bool, fell_back: bool, alive: bool) -> bool {
    hosted && !fell_back && alive
}

/// A player-start wait's decided outcome; `None` from `player_wait`/`player_swap_wait` means still starting.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PlayerWait {
    /// The player's window is up (swap: the host registration changed hands): the video is on screen from here and the media it was started for is the preview.
    Arrived,
    /// The player is not coming: dead, hover moved on, or past `VIDEO_START_WAIT_SECS`.
    Abandoned,
}

/// How a hover player's start wait stands: `Some(Arrived)` iff `window_up && player_alive` (cap included — ending a live player with a window would take the picture away); `Some(Abandoned)` if `!player_alive` (even with a window up: a process leaves a handle, not a window, so a window with no live player is no preview) or `waited >= VIDEO_START_WAIT_SECS`; else `None`.
///
/// WHY the cap: a spinner that never ends is worse than the desktop it leaves behind.
pub(super) fn player_wait(
    window_up: bool,
    player_alive: bool,
    waited: Duration,
) -> Option<PlayerWait> {
    if window_up && player_alive {
        return Some(PlayerWait::Arrived);
    }

    if !player_alive || waited >= Duration::from_secs(VIDEO_START_WAIT_SECS) {
        return Some(PlayerWait::Abandoned);
    }

    None
}

/// How an external-player swap's wait stands: `player_wait`'s rule applied to the swap's signal — `picture` = `pin_film_thumbnail::the_source_is_standing_try(pid)` (this swap player's source registration is the one the host draws). `Some(Arrived)` iff `picture && player_alive` (bound or no bound); `Some(Abandoned)` if `!player_alive` (a dead process leaves a window nothing draws into) or `waited >= VIDEO_START_WAIT_SECS`; else `None`.
///
/// WHY the picture, not window-up: a player window appears tens–hundreds of ms before it draws, and installing on window-up would resize the box over the old film (`pin_swap::PinSwapHold`). WHY the same `VIDEO_START_WAIT_SECS` as a hover: the handover (`pin_film_thumbnail::hand_the_picture_over`) changes at that cap, so the box and the frame in it change together; a swap tick waits over the outgoing film, and the bound is the handover bound rather than a second number. Caller: `pin_swap::PinSwapHold::settle` (external-player route; the native route uses `pin_swap::pin_swap_wait`).
pub(super) fn player_swap_wait(
    picture: bool,
    player_alive: bool,
    waited: Duration,
) -> Option<PlayerWait> {
    if picture && player_alive {
        return Some(PlayerWait::Arrived);
    }

    if !player_alive || waited >= Duration::from_secs(VIDEO_START_WAIT_SECS) {
        return Some(PlayerWait::Abandoned);
    }

    None
}

/// Stop the media's playback and drop what it owns; call on the preview loop thread (the media-engine session is thread-local there).
pub(super) fn stop_video_playback(media: &mut MediaData) {
    // CONTRACT: the one take-down for both routes — the media engine (frame-server session drawn into this app's own window, `NativeVideo`/`Audio`, stopped by `video_player::stop` on this thread) and external players (`media.video_process`, ended by `kill_player_process`). Callers: hover hide/abandoned load (`pin_lifecycle::take_the_hover_down`), a new preview replacing the media (`event_loop` non-upgrade paths), the `Videos` gate closing (replayed hover falls to the no-layout hide), resume-from-sleep reset, display change (`window_proc::reset_preview_after_display_change`), hover-host fallback relaunch, pin swap/abandoned hold (`pin_swap`), pin hold-without-key (`pin_playback::hold_pinned_player_without_a_key`), pin end (`PreviewMessage::Hide`).
    //
    // ORDER: flush audio-seek memory first — the hover is ending and the position is settled while the clock that measured it is still alive (`audio_seek::flush`).
    audio_seek::flush();

    // GOTCHA: `video_player::playback::SESSION` is thread-local, so the engine half only works on the preview loop thread; a take-down on another thread (Explorer hook's `requests::hide_preview`) must call only `kill_player_process`.
    if media.media_type.is_native_video() || media.media_type.is_audio() {
        video_player::stop();
    }

    kill_player_process(media);

    // With no pin up the hover's own host is the picture no longer and goes down on this (its creating) thread, so no black top-level window outlives the hover (`hover_film_host`). GOTCHA: a host holding a warm model stays off screen with its registration for the next hover of that file — `hover_film_host::keep_a_model_warm` has already taken the process and hidden the host.
    if !pinned() && !hover_film_host::a_model_is_kept_warm() {
        unsafe { hover_film_host::take_down_the_hover_film_host() };
    }
}

/// End the preview's player process, if any, and forget its window; safe from any thread.
///
/// CONTRACT: the half of a take-down any thread may run — a process is ended by its handle, and the media-engine session is never touched (`video_player::playback::SESSION` belongs to the preview thread; see `stop_video_playback`). Caller on the Explorer hook thread: `requests::hide_preview`.
pub(super) fn kill_player_process(media: &mut MediaData) {
    // INVARIANT: the mpv resident is the one player this app does not kill — `mpv_resident::finish` sends `stop` only (mpv idles, its window stays up) so the next hover reuses it (`mpv_resident`). Every other pid, a pin's included, is killed below.
    if let Some(pid) = media.video_process.as_ref().map(|process| process.id()) {
        if mpv_resident::finish(pid) {
            media.video_process = None;
            // GOTCHA: the resident process stays alive, so clear the on-screen bookkeeping here — `clear_video_process_state` drops the image entry, CASes `VIDEO_PID -> 0` (then clears `VIDEO_HWND`, forgets the `engine_processes` record and takes down a hover host it held) and refreshes `A_PLAYER_MAY_BE_RUNNING` (see `ffplay_window::clear_video_process_state`).
            ffplay_window::clear_video_process_state(pid);
            return;
        }
    }

    // INVARIANT: a hover's f3d model viewer is kept warm rather than killed — `hover_film_host::keep_a_model_warm` hides the host and takes the process out of `media.video_process` so the next hover of the same file re-shows it; false when pinned, not a `Model`, or the picture is not composed. Only that road returns here; films, a pin's player and every other kind are killed below.
    // `VIDEO_HWND` is cleared because the kept viewer is off screen.
    if hover_film_host::keep_a_model_warm(&mut media.video_process, Some(media.media_type)) {
        VIDEO_HWND.store(0, Ordering::SeqCst);
        return;
    }

    let killed = media.video_process.as_ref().map(|process| process.id());
    if let Some(ref mut process) = media.video_process {
        // ORDER: drop the pipe and the audio guard before the kill — a command or a `Silent` cure written to a player that is being ended would reach nobody (see `mpv_ipc::forget_pipe`, `audio_guard::a_player_ended`).
        mpv_ipc::forget_pipe(process.id());
        audio_guard::a_player_ended(process.id());
        // Kill only, never wait: a process stuck in kernel I/O would block the caller (possibly the Explorer hook thread) indefinitely; the leftover sweep confirms death and clears `VIDEO_PID` (`ffplay_window::kill_stray_video_process`).
        // GOTCHA: a resident a pin took over is no longer the resident's to stop (`mpv_resident::finish` answered false — its record was dropped by `mpv_resident::a_pin_took_it_over`), and `PlayerProcess::kill` on `Served` is a no-op, so it is ended by its image-verified pid instead (`ffplay_window::terminate_player_pid`).
        #[cfg(not(test))]
        let was_taken_over = matches!(process, PlayerProcess::Served(_));
        #[cfg(test)]
        let was_taken_over = false;
        if was_taken_over {
            ffplay_window::terminate_player_pid(process.id());
        } else {
            let _ = process.kill();
        }
        // CONTRACT: `playback_trace::wanted()` is `asked() || cfg!(test)`; the `kill` line records `exit_confirmed()` — a zero-timeout wait on the held handle (`None` = no handle, e.g. `Served`/test `Noted`, printed `-`) — because a player that outlives its kill still holds what it held (an audio endpoint among it) for the next player to get past (see `playback_trace::a_kill`).
        if playback_trace::wanted() {
            note_playback_trace!(
                "{}",
                playback_trace::a_kill(process.id(), process.exit_confirmed(), "player")
            );
        }
    }
    media.video_process = None;
    // INVARIANT: only the hover host whose recorded player is `pid` goes down — a pin's teardown passes the pin's player and must not take the hover's host (`hover_film_host::take_down_the_hover_film_host_if_it_held`).
    if let Some(pid) = killed {
        unsafe { hover_film_host::take_down_the_hover_film_host_if_it_held(pid) };
    }
    // GOTCHA: `VIDEO_PID` stays recorded until the process is confirmed gone (a surviving ffplay can still be found and killed); only the window handle is forgotten here.
    VIDEO_HWND.store(0, Ordering::SeqCst);
}

/// Placement decision for a player's window, read by both raisers (`ensure_video_window_topmost`, `ffplay_window::apply_noactivate_to_hwnd`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PlayerOrder {
    /// Place the window and re-raise the pin over it when `pin_holds_the_front()`.
    ///
    /// CONTRACT: the window goes to `box_` at the insert-after `player_insert_after()` names (topmost band when no pin is up or the pin is Always On Top; directly below the pin's window otherwise); the pin is re-raised only when it holds the front. The film is the picture; the pin's window is what keeps the press on it (see `place_player_window`).
    Raise,
    /// No raise: a strip of the pin's chrome, the volume popup or the card's menu is drawn over the film.
    ///
    /// CONTRACT: a visible window is left where it stands; a hidden one is still put back in the band without a z-order change (`put_a_player_that_is_not_on_screen_back`).
    Leave,
}

// INVARIANT: thread-local record of the last `player_order` answer on this thread — the suite runs in parallel, so another test's raiser must not answer for this one's. Test builds only (the release binary carries none of it); read via `last_player_order`.
#[cfg(test)]
thread_local! {
    static LAST_PLAYER_ORDER: std::cell::Cell<Option<PlayerOrder>> =
        const { std::cell::Cell::new(None) };
}

/// Last `player_order` answer on this thread (`None` before any raiser asks); test-only (see `LAST_PLAYER_ORDER`).
#[cfg(test)]
pub(super) fn last_player_order() -> Option<PlayerOrder> {
    LAST_PLAYER_ORDER.with(|order| order.get())
}

/// Record `player_order`'s answer for this thread's test (see `LAST_PLAYER_ORDER`).
#[cfg(test)]
fn note_player_order(order: PlayerOrder) {
    LAST_PLAYER_ORDER.with(|held| held.set(Some(order)));
}

// INVARIANT: thread-local count of the pin re-raises `place_player_window` performed on this thread (test builds only). `take_pin_re_raises` reads and clears in one step, so a test sees only the placement it caused.
// WHY separate from `LAST_PLAYER_ORDER`: the answer is one fact, but what a placement does with it is two — the window placed and the pin put back over it — so the answer alone cannot tell a raise that leaves the pin under the film from one that does not.
#[cfg(test)]
thread_local! {
    static PIN_RE_RAISES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Take the count of pin re-raises on this thread since the last take, clearing it (`PIN_RE_RAISES`); test-only.
#[cfg(test)]
pub(super) fn take_pin_re_raises() -> usize {
    PIN_RE_RAISES.with(|held| held.replace(0))
}

/// Count one `place_player_window` re-raise on this thread for tests (`PIN_RE_RAISES`).
#[cfg(test)]
fn note_pin_re_raise() {
    PIN_RE_RAISES.with(|held| held.set(held.get() + 1));
}

/// Placement answer for a player's window, from the facts both raisers can read.
///
/// CONTRACT: depends only on `(chrome_up, volume_open, menu_open)`; `_image` and `_pinned` are accepted for the callers/tests and deliberately unread — every film, mpv's included, gets `Raise` when no hold-off is up and `Leave` when one is.
///
/// WHY every film is raised, mpv's included: a top-level film left in the ordinary band is covered by Explorer the moment the user clicks into it, while the band painted for the film goes on taking the press (`paint::film_band_is_hit_testable`). Callers read the image from the player-process record, not the media (`video_process_image_for(pid).unwrap_or_else(video_process_image)` here, `ffplay_window::player_image_or_latest` in the monitor pass) — the media is a fact about the file, not about whose window stands in the band.
///
/// Hold-offs (a strip of the pin's chrome, the volume popup, the card's menu) apply to mpv's film as they do to FFmpeg's: a raise of the film under a pin that holds the front puts the film over the caption/transport the pin draws into the band (`pin_chrome_layout::pin_overlay_chrome`), then the pin is re-raised over it — a two-step reorder per tick, per monitor pass and per drag move, which is the chrome blink that was seen. What keeps the film visible under the chrome instead is a top-level mpv's own `--ontop` band from its first frame (`video_launch::mpv_args`), and what keeps the press the pin's is the pin's own raise, which the tick's chrome block and the volume road already do (`event_loop`, `pin_input::toggle_pin_volume`, `bring_the_video_window_to_the_front`). A band that has moved still owes the film its place, which travels without a raise (`pin_lifecycle::ensure_pinned_sibling_box`).
///
/// The card's menu is a hold-off of the same kind for a window of its own (`pin_menu_window`): the panel is drawn over the film and every raise it gets is `render_pin_menu`'s own (called every tick from `event_loop`); a film raise would leave the film over the panel until the next tick, a blink wherever the panel overlaps the picture (`pin_menu::pin_menu_open`).
///
/// The media engine's route never places a window at all: its band is painted into this app's own window and it begins no player, so with `VIDEO_HWND == 0` both raisers find nothing to place (`only_an_mpv_players_window_is_placed_with_the_pins_chrome_up` in `src/ui/preview_window/tests/probes.rs`).
pub(super) fn player_order(
    _image: &str,
    _pinned: bool,
    chrome_up: bool,
    volume_open: bool,
    menu_open: bool,
) -> PlayerOrder {
    // INVARIANT: any hold-off forces `Leave` for every image and pin state — a raise would put the film over the caption/bar drawn into the band and over the card menu's own window (see the note above, `pin_lifecycle::ensure_pinned_sibling_box`).
    let order = if chrome_up || volume_open || menu_open {
        PlayerOrder::Leave
    } else {
        PlayerOrder::Raise
    };

    #[cfg(test)]
    note_player_order(order);

    order
}

/// Place a player's window at `box_` and re-raise the pin over it when applicable; the one placement both raisers use.
///
/// CONTRACT: the insert-after is `player_insert_after()` — `HWND_TOPMOST` when no pin is up or the pin is Always On Top, the pin's own window when a pin keeps the ordinary band, `HWND_NOTOPMOST` when the pin handle is invalid or no longer a live window. Callers' `flags` must not carry `SWP_NOZORDER`: `SetWindowPos` ignores its insert-after argument under that flag, so the window keeps whatever z-order it had, and any ordinary window the user activates (Explorer first) is raised over the film while the band painted for it goes on taking the press (`paint::film_band_is_hit_testable`). Both raisers call this, so they cannot disagree about the band or about what has to stand over it (see `ensure_video_window_topmost`, `ffplay_window::apply_noactivate_to_hwnd`).
///
/// CONTRACT: the pin is re-raised (`pin_input::raise_pinned_window`) only when `order == Raise && pin_holds_the_front()`. A pin that holds the front is topmost with the film, where last raise wins, and this app raises the player on every tick and monitor pass — so the order is put in rather than left to whoever raised last. A pin that does not hold the front has just had the film placed directly below its window (`player_insert_after`), so there is nothing to re-raise. What the pin owes above the film is the caption and transport bar drawn into the band (`pin_chrome_layout::pin_overlay_chrome`) and the press on the picture. This is this app's half of the belt-and-braces with a top-level mpv's own `--ontop`.
///
/// A hover has no pin, so its raise re-raises nothing. A `Leave` never reaches here (both raisers refuse it first; `player_order`), and the three hold-offs are answered where they are caused: a chrome strip and the volume popup by the pin's own raise (`event_loop`'s chrome block, `pin_input::toggle_pin_volume`, `bring_the_video_window_to_the_front`), the card's menu by its own window re-raised every tick (`pin_menu_window::render_pin_menu`).
///
/// Where the window goes is the caller's box and flags: the monitor's `SWP_NOMOVE`/`SWP_NOSIZE` and a tick's box are the same placement either way.
///
/// SAFETY: `hwnd` is a live player window handle (or test stand-in); `flags` are `SetWindowPos` flags without `SWP_NOZORDER`; the pin handle comes from `PREVIEW_HWND` and `raise_pinned_window` acts only on this app's own windows.
pub(super) unsafe fn place_player_window(
    hwnd: HWND,
    order: PlayerOrder,
    box_: ScreenRegion,
    flags: SET_WINDOW_POS_FLAGS,
) {
    // INVARIANT: a film begun in the pin's host is not placed here. The host is a top-level `WS_POPUP` window that owns the pin's chrome (`pin_film_host::own_the_pin_window` sets the pin's `GWLP_HWNDPARENT` to the host) and shows the player's own window through a DWM thumbnail; the player's window is not the band and this road does not place it — its one placement is the thumbnail road's (`pin_film_thumbnail::the_one_placement`). The host's box is set by `pin_lifecycle::ensure_pinned_sibling_box` -> `pin_film_host::place_the_pin_film_host` (`pin_film_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        return;
    }

    let (x, y, width, height) = box_;
    let _ = SetWindowPos(hwnd, player_insert_after(), x, y, width, height, flags);

    // CONTRACT: re-raise only for `Raise` when `pin_holds_the_front()` — a hover has no pin; a pin that does not hold the front just had the film put directly below its window (`player_insert_after`), so there is nothing to raise it over.
    let re_raise = order == PlayerOrder::Raise && pin_holds_the_front();

    #[cfg(test)]
    if re_raise {
        note_pin_re_raise();
    }

    if re_raise {
        raise_pinned_window(HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _));
    }
}

/// The insert-after handle for a player's window: the topmost band when no pin is up or the pin is Always On Top, the pin's own window when a pin keeps the ordinary band, `HWND_NOTOPMOST` when that pin has no handle yet or its handle is no longer a window.
///
/// CONTRACT: the question is `pinned()` and `pin_always_on_top()`, never `pin_holds_the_front()`. A hover's film holds the topmost band because nothing of this app's stands over it, and so does an Always-On-Top pin's film (the setting's band). A pin in the ordinary band owes its film the place directly below itself; a film put in the topmost band instead floats over whatever the user is working in with `Always On Top` off. What the chrome is owed is the *film's* place: placed directly below the pin, the film is seen through the band and drawn over by the caption and bar, and the pair keeps the z-order place the user's clicks gave it. An insert-after handle that is not topmost also takes the window out of the topmost band, which is how a film adopted from a hover is demoted to an ordinary window.
///
/// GOTCHA: asking `pin_holds_the_front()` instead puts a demoted pin's film back in the topmost band on the next placement (every tick) — a picture floating over every program with `Always On Top` off.
///
/// XREF: an engine page is not asked this — it stands in front of the pin, because a browser surface blended through the band's hole goes black on resize (`src/engines/webview_preview/host.rs::Host::put_window`).
pub(super) fn player_insert_after() -> HWND {
    // INVARIANT: ordinary-band pins (`pinned() && !pin_always_on_top()`) get their film below their own window; only no pin or an Always-On-Top pin gets `HWND_TOPMOST`.
    if !pinned() || pin_always_on_top() {
        return HWND_TOPMOST;
    }

    let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    // SAFETY: `IsWindow` only reads whether the handle names a live window; a destroyed window
    // answers false. GOTCHA: a stale non-null handle (the pin window destroyed behind the slot's
    // back) handed to `SetWindowPos` as insert-after makes that call fail on an invalid window,
    // leaving the film where it was (`bf3-d` #9) — fall back to `HWND_NOTOPMOST` instead.
    if pin.is_invalid() || !unsafe { IsWindow(pin).as_bool() } {
        // INVARIANT: a pin with no window of its own yet (or whose window has gone) has nothing
        // for the film to go under; `HWND_NOTOPMOST` puts it in the ordinary band (where it was
        // going anyway).
        HWND_NOTOPMOST
    } else {
        pin
    }
}

/// Put a pinned film directly below the pin's own window so the caption and transport bar draw over the picture, without raising either window.
///
/// CONTRACT: this is the whole of what raising a pin that does not hold the front means (`pin_input::raise_pinned_window`): the pin is not raised (it holds no topmost band); the film is the window that may be moved to give the chrome its place.
///
/// SAFETY: `VIDEO_HWND` is a player window this app started (or a test stand-in); invalid/stale handles are dropped by `is_invalid`/`IsWindow` above, and `SetWindowPos` only reorders (neither window moved or sized).
pub(super) unsafe fn put_player_under_the_pin() {
    let player = HWND(VIDEO_HWND.load(Ordering::SeqCst) as *mut _);
    if player.is_invalid() || !IsWindow(player).as_bool() {
        return;
    }

    let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    if pin.is_invalid() || pin == player {
        return;
    }

    // SAFETY: `player` is a live player window this app's player opened (checked by `IsWindow` above; the media engine publishes no `VIDEO_HWND`), and `pin` is this app's preview/pin window (`PREVIEW_HWND`, checked non-invalid and not `player`); `SetWindowPos` only reorders, and a window that has since gone fails the call without acting.
    let _ = SetWindowPos(
        player,
        pin,
        0,
        0,
        0,
        0,
        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
    );
}

/// Whether the player's window is directly below the pin's (the window immediately above the player is `pin`); keeps the tick from re-asking the Shell for an order it already has.
///
/// CONTRACT: `true` when `VIDEO_HWND` is absent/invalid — a picture, a page, the media engine's own rows or a hosted film has no top-level player window, so there is nothing out of place to report.
///
/// SAFETY: no caller precondition; an invalid `VIDEO_HWND` answers `true` and `GetWindow` only reads z-order.
pub(super) unsafe fn player_is_under_the_pin(pin: HWND) -> bool {
    let player = HWND(VIDEO_HWND.load(Ordering::SeqCst) as *mut _);
    if player.is_invalid() {
        return true;
    }

    GetWindow(player, GW_HWNDPREV).is_ok_and(|above| above == pin)
}

/// Mirror `pin_lifecycle::pin_holds_the_front()` onto a pinned top-level mpv film's own `ontop` property (`mpv_ipc::set_ontop`).
///
/// WHY: a top-level mpv film launches `--ontop` (hover or pin) unless drawn behind a host (`behind_the_host` in `video_launch::mpv_args`), and a pin that adopts a hover's player keeps the flags it was begun with. A pin that does not hold the front would otherwise leave its topmost film covering the program the user is working in and taking clicks in the overlap while the pin belongs behind. `start_mpv_video_playback` corrects a fresh pin's launch; this road re-asks when the front changes or a hover's player is adopted (config reload, take-up, following-band raise, demotion to the ordinary band).
///
/// CONTRACT: no-op unless `pinned()`, not hosted (`pin_film_host::the_pinned_player_was_begun_in_the_host`), and `VIDEO_PID`'s recorded image is `MPV_IMAGE_NAME`. FFmpeg's player is placed by this app and has no `ontop` property; a hosted film launches behind the host with no `--ontop` and is ordered as a host/pin pair (`pin_film_host::place_the_pin_in_the_band`).
pub(super) fn settle_pinned_mpv_ontop() {
    if !pinned() {
        return;
    }

    // INVARIANT: a film begun in the pin's host is not asked — it launches without `--ontop` (`behind_the_host`); the host (top-level `WS_POPUP` showing the player's window via thumbnail) is the visible band, ordered with the pin as a pair (`pin_film_host::place_the_pin_in_the_band`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        return;
    }

    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid == 0 || video_process_image_for(pid) != Some(MPV_IMAGE_NAME) {
        return;
    }

    let _ = mpv_ipc::set_ontop(pid, pin_holds_the_front());
}

/// Last `(window, answer)` pair `trace_the_raised_film_with` wrote; starts `(0, "")`.
///
/// INVARIANT: a trace line is written only when `(window, answer)` changes, so a trace reads transitions rather than per-tick polling (measured: 938 of a 114 s run's lines were this family and `host visible`); the raise road is asked every tick.
static LAST_RAISED_FILM: Lazy<Mutex<(isize, &'static str)>> = Lazy::new(|| Mutex::new((0, "")));

/// Write the film-window trace line `answer` for `window`, only if it differs from the last written pair (see `trace_the_raised_film_with`).
fn trace_the_raised_film(window: isize, answer: &'static str) {
    trace_the_raised_film_with(window, answer, || answer.to_string());
}

/// Whether `(window, answer)` differs from `last` (the pair last written); the same pair is per-tick polling, not a transition.
fn the_raise_is_new(last: (isize, &str), window: isize, answer: &str) -> bool {
    last != (window, answer)
}

/// `trace_the_raised_film` with the line built only on a change (`line` names the shown window handle, not worth formatting every tick).
///
/// GOTCHA: `line()` runs while `LAST_RAISED_FILM` is held and after `*last` is updated.
fn trace_the_raised_film_with(window: isize, answer: &'static str, line: impl FnOnce() -> String) {
    let Ok(mut last) = LAST_RAISED_FILM.lock() else {
        return;
    };
    if !the_raise_is_new(*last, window, answer) {
        return;
    }
    *last = (window, answer);
    let said = line();
    note_pin_trace!("{}", said);
}

/// Place, style and show a film's window for this pass, or reveal the hosted film host; true iff the hosted route was taken or a top-level player window was placed and shown.
///
/// CONTRACT: handles every route — a pinned film in the pin's host (reveals the host once `pin_film_host::the_host_is_drawing`), a hover film in the hover host (places the host at this box, shows once `hover_film_host::the_hover_picture_is_ready`), a top-level player window (re-applies style by pid, re-asserts `player_ex_style_for`, calls `place_player_window`), and the media engine (no `VIDEO_HWND`, returns false). A `Raise` places the window and re-raises the pin over it where applicable; the hold-offs (pin chrome, volume popup, card menu) live in `player_order`, asked by both raisers (`ensure_video_window_topmost`, `ffplay_window::apply_noactivate_to_hwnd`), so seek, resize, first-show and monitor-pass roads all honour them rather than each call site guarding.
///
/// CONTRACT: what a hold-off refuses is the raise, never the band. A hidden player window is put back in the band without a z-order change (`put_a_player_that_is_not_on_screen_back`) — the band's rows are this app's own alpha-1 transparent pixels painted for that window to show through (`paint::film_band_is_hit_testable`), so one left hidden is a hole showing the desktop. A visible window is left where it stands.
pub(super) fn ensure_video_window_topmost(x: i32, y: i32, width: i32, height: i32) -> bool {
    // INVARIANT: a collapsed pin places nothing — not even the hidden window a hold-off would put back (that would be a chrome-less film beside the bubble; `pin_bubble::hide_pinned_windows`). A bubble paints its own picture from frames read beside the player (`bubble_stream`), so there is no player window to carry into the circle or to restore.
    if pin_is_collapsed() {
        trace_the_raised_film(0, "topmost skipped: pin collapsed");
        return false;
    }
    // INVARIANT: a film begun in the pin's host is not ordered, styled or raised here — the host (a top-level `WS_POPUP` that owns the pin's chrome and shows the player's window through a DWM thumbnail) is the picture, and the player's own window is not the band. This pass only reveals the host. Asked of the pairing (`the_pinned_player_was_begun_in_the_host`), not the host alone: a pin that took up a hover's top-level player has a host standing empty until a relaunch fills it, and that player still has a window this road places (`pin_film_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        // CONTRACT: reveal the host only once `the_host_is_drawing()` — a host shown empty is a black rectangle over the band (the hover's film blanked; `pin_film_host::create`). "Drawing" is the standing registration in the host, not the newest `VIDEO_PID`: during a relaunch's wait the previous player is frozen and still what the host draws, so asking the newest player would call the pin empty at a seek's instant and drop the z-order re-assert for the wait (`pin_film_host::the_host_is_drawing`).
        //
        // The box this road was handed is a top-level player's, not the band's: the host's box is the pin's, set by `pin_lifecycle::ensure_pinned_sibling_box` -> `pin_film_host::place_the_pin_film_host`.
        let host = pin_film_host::film_host().map_or(0, |host| host.0 as isize);
        if pin_film_host::the_host_is_drawing() {
            trace_the_raised_film(host, "topmost shown: pin host drawing");
            // SAFETY: the host is this app's own top-level `WS_POPUP` window (`film_host()`, the pin's host or a promoted hover host) and `set_the_pin_film_host_visible` acts only on that slot; `ShowWindow` reports rather than faults.
            unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
        } else {
            trace_the_raised_film(host, "topmost skipped: pin host not drawing yet");
        }
        return true;
    }
    // INVARIANT: a hover film begun in the hover's host is not ordered, styled or raised here either — the hover host (a top-level `WS_POPUP` showing the player's window via thumbnail) is the picture; it is placed at this box (`place_the_hover_film_host`) and shown only once `the_hover_picture_is_ready`; neither host nor player window is enumerated/styled (`hover_film_host`).
    let hover_pid = VIDEO_PID.load(Ordering::SeqCst);
    // GOTCHA: skip a model kept warm (`the_warm_model_is`) — it is a hover the user has left; showing it here would bring the hover back on the topmost cadence (`hover_film_host::keep_a_model_warm`).
    if hover_film_host::the_hover_player_was_begun_in_the_host(hover_pid)
        && !hover_film_host::the_warm_model_is(hover_pid)
    {
        unsafe { hover_film_host::place_the_hover_film_host((x, y, x + width, y + height)) };
        let host = hover_film_host::hover_film_host().map_or(0, |host| host.0 as isize);
        // CONTRACT: show only once the Shell has composed the adopted source in the host — a host shown before that is black (`hover_film_host::the_hover_picture_is_ready`).
        if hover_film_host::the_hover_picture_is_ready(hover_pid) {
            trace_the_raised_film(host, "topmost shown: hover host drawing");
            unsafe { hover_film_host::set_the_hover_film_host_visible(true) };
        } else {
            trace_the_raised_film(host, "topmost skipped: hover host not drawing yet");
        }
        return true;
    }
    // One answer for both raisers (`player_order`): a hold-off (pin chrome, volume popup, card menu) places nothing; `Raise` places the window and re-raises the pin over it where applicable (`place_player_window`).
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let image = video_process_image_for(pid).unwrap_or_else(video_process_image);
    let order = player_order(
        image,
        pinned(),
        pin_chrome_up(),
        pin_volume_open(),
        pin_menu_open(),
    );
    if order == PlayerOrder::Leave {
        trace_the_raised_film(0, "topmost skipped: raise held off");
        // Hold-off refuses the raise, not the band: a hidden player window goes back in the band with `SWP_NOZORDER`, a visible one is left untouched.
        put_a_player_that_is_not_on_screen_back(x, y, width, height);
        return false;
    }

    // WHY per pass: ffplay can recreate its window and drop the ex-style; `try_apply_noactivate_style` re-finds the window by pid and re-asserts `player_ex_style_for` (the same list the monitor pass asserts).
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid != 0 {
        unsafe {
            let _ = try_apply_noactivate_style(pid);
        }
    }

    let hwnd_val = VIDEO_HWND.load(Ordering::SeqCst);
    if hwnd_val == 0 {
        trace_the_raised_film(0, "topmost skipped: no player hwnd");
        return false;
    }

    unsafe {
        let hwnd = HWND(hwnd_val as *mut std::ffi::c_void);
        if hwnd.is_invalid() {
            trace_the_raised_film(0, "topmost skipped: player hwnd invalid");
            VIDEO_HWND.store(0, Ordering::SeqCst);
            return false;
        }

        // GOTCHA: re-assert the ex-style in case the player modified it; `player_ex_style_for` is the one list the monitor pass uses too.
        let current_style = GetWindowLongPtrW(hwnd, GWL_EXSTYLE);
        let new_style = player_ex_style_for(current_style);
        if new_style != current_style {
            SetWindowLongPtrW(hwnd, GWL_EXSTYLE, new_style);
        }

        place_player_window(
            hwnd,
            order,
            (x, y, width, height),
            SWP_NOACTIVATE | SWP_SHOWWINDOW,
        );
        let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
        trace_the_raised_film_with(hwnd.0 as isize, "topmost shown: player hwnd", || {
            // WHY: the player's window is another process's, shown by a process that may not hold the foreground — log what it landed over and who held the front at the show (`pin_trace::what_is_above`, `a_window_description(GetForegroundWindow())`) rather than guessing from the hole left behind.
            format!(
                "topmost shown: player hwnd {hwnd:?} above={} foreground={}",
                pin_trace::what_is_above(hwnd),
                pin_trace::a_window_description(GetForegroundWindow())
            )
        });
    }

    true
}

/// Tick road for a film owed the front: raise the pin when `pin_volume_open()` (the popup is drawn into the pin window), else `ensure_video_window_topmost(video_pos)`.
///
/// XREF: called from `event_loop`'s topmost cadence gate when `pin_film_host::the_video_window_is_owed_the_front(current_video_path)` and `!pin_is_collapsed()`; the pinned hosted film's reveal goes through the same `ensure_video_window_topmost` hosted branch as every other film.
pub(super) fn bring_the_video_window_to_the_front(video_pos: ScreenRegion) {
    if pin_volume_open() {
        unsafe { raise_pinned_window(HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _)) };
    } else {
        let _ = ensure_video_window_topmost(video_pos.0, video_pos.1, video_pos.2, video_pos.3);
    }
}

/// Put a player's window back in the band when it is not on screen, without a raise and without a z-order change (`SWP_NOZORDER`).
///
/// WHY: a hold-off (pin chrome, volume popup, card menu; `player_order`) refuses the *raise* — which would carry the film over the strip the pin paints into the band (`pin_chrome_layout::pin_overlay_chrome`) — not the band. A hidden player window in the band leaves a hole showing the desktop, because the band's rows are this app's own alpha-1 transparent pixels painted for the player's window to show through (`paint::film_band_is_hit_testable`). A visible window is left standing.
///
/// CONTRACT: `SWP_NOZORDER` leaves the order exactly where it is (the `HWND_TOPMOST` insert-after is ignored): nothing is raised, so nothing has to be put back (`place_player_window`; `pin_lifecycle::ensure_pinned_sibling_box` moves a film with the band the same way for the same reason).
fn put_a_player_that_is_not_on_screen_back(x: i32, y: i32, width: i32, height: i32) {
    let hwnd_val = VIDEO_HWND.load(Ordering::SeqCst);
    if hwnd_val == 0 {
        return;
    }

    unsafe {
        let hwnd = HWND(hwnd_val as *mut std::ffi::c_void);
        if !IsWindow(hwnd).as_bool() || IsWindowVisible(hwnd).as_bool() {
            return;
        }

        let _ = SetWindowPos(
            hwnd,
            HWND_TOPMOST,
            x,
            y,
            width.max(1),
            height.max(1),
            SWP_NOACTIVATE | SWP_NOZORDER | SWP_SHOWWINDOW,
        );
    }
}

/// Whether the player's window is standing over the pin in the topmost band right now (the chrome block's raise question).
///
/// WHY read from the live z-order rather than bookkeeping: both windows are topmost (an Always-On-Top pin, a top-level mpv film `--ontop`), so which stands in front is which was raised last (`place_player_window`) — and the film is not raised by this app alone: mpv holds its own band and stands itself back up on it (`video_launch::mpv_args`), leaving the film over the pin, and with it over the caption and transport bar the pin draws into the band (`pin_chrome_layout::pin_overlay_chrome`). The app's hold-offs (`player_order`) stop *this app* putting the film there; nothing stops the player.
///
/// CONTRACT: the walk starts at `GetWindow(pin, GW_HWNDPREV)` and climbs while windows carry `WS_EX_TOPMOST`, ending at the first non-topmost window (the band's end) — so the cost is the band's length, not the desktop's. A player window that is not on screen covers nothing (`false`), and `VIDEO_HWND == 0` (a hover, the media engine painting this app's own rows, a hosted film) is nobody standing over anything.
///
/// SAFETY: no caller precondition; `pin` is a pin window handle (invalid/absent yields `false` via `GetWindow`), and the walk only reads z-order and ex-styles.
pub(super) unsafe fn player_stands_over_the_pin(pin: HWND) -> bool {
    let player = HWND(VIDEO_HWND.load(Ordering::SeqCst) as *mut std::ffi::c_void);
    if player.is_invalid() || !IsWindowVisible(player).as_bool() {
        return false;
    }

    let mut above = GetWindow(pin, GW_HWNDPREV).unwrap_or_default();

    while !above.is_invalid() {
        if above == player {
            return true;
        }

        // INVARIANT: the topmost band ends at the first non-`WS_EX_TOPMOST` window above the pin; nothing above that one can be over the pin.
        if GetWindowLongPtrW(above, GWL_EXSTYLE) & WS_EX_TOPMOST.0 as isize == 0 {
            return false;
        }

        above = GetWindow(above, GW_HWNDPREV).unwrap_or_default();
    }

    false
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Test fixture: a 1080x1920 displayed film whose 1080x1080 frame means non-square pixels.
    fn the_measured_geometry() -> VideoGeometry {
        VideoGeometry {
            width: 1080,
            height: 1920,
            frame_width: 1080,
            frame_height: 1080,
            crop: None,
            duration: None,
            subtitles: SubtitleStreams::default(),
            sidecar: None,
            derived: None,
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }
    }

    /// The filter chain squares the pixels at the displayed shape and never merely erases the ratio: `setsar=1` alone discards a pixel aspect, so a film whose displayed shape differs from its frame gets `scale=<width>:<height>,setsar=1` appended after the crop; the crop leads in the frame's own pixels; a square-pixel film with no crop and an unmeasured film get no filter at all (`None`).
    #[test]
    fn the_chain_squares_the_pixels_of_a_measured_film_and_never_drops_the_ratio() {
        let cropped = VideoGeometry {
            width: 1080,
            height: 1920,
            frame_width: 1080,
            frame_height: 1080,
            crop: Some(VideoCrop {
                x: 40,
                y: 0,
                width: 1000,
                height: 1080,
            }),
            ..the_measured_geometry()
        };

        let chain = the_video_chain(Some(&cropped)).expect("a measured film has a chain");
        assert_eq!(
            chain, "crop=1000:1080:40:0,scale=1080:1920,setsar=1",
            "the crop stays in the frame's own pixels and leads, and the ratio is applied to the \
             pixels at the displayed shape rather than discarded"
        );

        let whole = the_measured_geometry();
        assert_eq!(
            the_video_chain(Some(&whole)).as_deref(),
            Some("scale=1080:1920,setsar=1"),
            "a film with nothing to crop is squared at the displayed shape and nothing else"
        );

        let ordinary = VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            ..the_measured_geometry()
        };
        assert_eq!(
            the_video_chain(Some(&ordinary)),
            None,
            "a square-pixel film with nothing to crop keeps the argv it had before: no filter, \
             no resample"
        );

        assert_eq!(
            the_video_chain(None),
            None,
            "and a file nothing measured is the frame as the file holds it, which is no filter"
        );
    }

    /// `the_raise_is_new` treats only a changed `(window, answer)` pair as new: the raise road runs every tick, so the same answer for the same window is one line and every transition is one more.
    #[test]
    fn a_raise_answer_is_written_when_it_changes_and_not_on_every_pass() {
        assert!(
            the_raise_is_new((0, ""), 0x1000, "topmost shown: pin host drawing"),
            "the first answer of a run is the state it began in"
        );
        let shown = (0x1000, "topmost shown: pin host drawing");
        assert!(
            !the_raise_is_new(shown, 0x1000, "topmost shown: pin host drawing"),
            "and the same answer for the same window is not written on every tick"
        );
        assert!(
            the_raise_is_new(shown, 0x1000, "topmost skipped: pin host not drawing yet"),
            "a source that is not drawing yet is a change"
        );
        assert!(
            the_raise_is_new(shown, 0x2000, "topmost shown: pin host drawing"),
            "and so is another window"
        );
    }

    /// A hand-begun viewer (`PlayerProcess::NeverShown`) answers the questions a player is asked: own id, non-blocking `try_wait`, its exit code (the stand-in exits 3), `exit_confirmed() == Some(true)`, and a report pipe handed out once that reaches EOF when the viewer exits (`never_shown`).
    #[test]
    fn a_hand_begun_player_answers_the_questions_a_player_is_asked() {
        let mut command = never_shown::a_stand_in_process();
        let begun = never_shown::spawn(&mut command).expect("a stand-in process this app holds");
        let mut player = PlayerProcess::NeverShown(begun);

        assert_ne!(player.id(), 0, "the process it began has an id");

        let mut waited = 0;
        while player.try_wait().expect("the wait is answerable").is_none() {
            assert!(waited < 100, "a process begun here ends within a moment");
            std::thread::sleep(Duration::from_millis(20));
            waited += 1;
        }
        let ended = player
            .try_wait()
            .expect("the wait is answerable")
            .expect("and the process has ended");
        assert_eq!(ended.code(), Some(3), "with the code it was begun to leave");
        assert_eq!(
            player.exit_confirmed(),
            Some(true),
            "which is the same answer the kill's own observation gives"
        );

        // CONTRACT: the report pipe's write end is closed in `spawn`, so the read end hits EOF when the viewer exits; `take_the_report_stream` hands it out once, a second ask returns `None`.
        let mut report = player
            .take_the_report_stream()
            .expect("the pipe the report arrives on");
        let mut bytes = Vec::new();
        assert_eq!(
            std::io::Read::read_to_end(&mut report, &mut bytes).expect("a closed pipe reads"),
            0,
            "and it closes with the viewer rather than being held open by this app"
        );
        assert!(
            player.take_the_report_stream().is_none(),
            "the report is handed to one reader"
        );
    }
}
