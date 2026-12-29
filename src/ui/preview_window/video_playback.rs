//! Starting and stopping a film: the launch itself, the wait for its window and for its first
//! frame, and putting the player's window back in front.

use super::pin_trace::note_pin_trace;
use super::playback_trace::note_playback_trace;
use super::*;

/// The one SDL renderer an FFmpeg film is ever begun with, and the escape hatch that names another.
///
/// **Direct3D 9 is the composed renderer and Direct3D 11 is the one that makes the panel flicker.**
/// SDL presents its Direct3D 11 surfaces through a flip-model DXGI swapchain, which Windows may hand
/// an independent-flip plane of its own; the display's adaptive sync then follows the film's 24-30 fps
/// cadence, so the panel swings between its floor and its maximum as each frame lands — measured here
/// with a 24 fps film playing, the blank interval went from 6.9 ms to 20.7 ms and back, mixing 144 Hz
/// and 48 Hz for as long as the film played. A VA panel's gamma moves with the rate, which is the
/// whole screen pulsing over a film the user is only watching. Direct3D 9 presents through the blt
/// model, which the desktop compositor copies into the desktop image: the same film, the same window,
/// the same launch otherwise, measured 6.95 ms p50 / 7.03 ms max — a steady 144 Hz. It is the same
/// reason mpv's film and this app's own video route never flicker: nothing of theirs is a flippable
/// top-level swapchain.
///
/// **Why the name is given rather than left to SDL.** SDL picks its own driver when none is named, and
/// the order is SDL's to change; the composed road is this app's requirement, not a fallback, so it is
/// asked for by name on every launch — hosted or not, pin or hover, because an unhosted FFmpeg window
/// is as flippable as a hosted one.
const FFPLAY_RENDERER_VARIABLE: &str = "RHP_FFPLAY_RENDERER";
const FFPLAY_COMPOSED_RENDERER: &str = "direct3d";

/// The renderer an FFmpeg film is begun with: the composed one, unless the machine's own hand names
/// another through `RHP_FFPLAY_RENDERER` (see [`the_renderer_asked_for`]).
pub(super) fn the_renderer_a_film_is_begun_with() -> String {
    the_renderer_asked_for(std::env::var(FFPLAY_RENDERER_VARIABLE).ok().as_deref())
}

/// The decision itself, with the escape hatch as a parameter: the launch is the only place that reads
/// the environment, and a test is then a call rather than an environment write every other launch in
/// the process would see.
///
/// **The hatch is for a machine the composed road cannot present on at all** — a driver with no usable
/// Direct3D 9, where the film would otherwise be a black band. Any name SDL knows may be given
/// (`software`, `opengl`, `direct3d11`, ...); naming a flip-model renderer brings the panel flicker
/// back with it, which is the trade it exists to make deliberately rather than by accident.
pub(super) fn the_renderer_asked_for(asked_by_hand: Option<&str>) -> String {
    match asked_by_hand.map(str::trim) {
        Some(name) if !name.is_empty() => name.to_string(),
        _ => FFPLAY_COMPOSED_RENDERER.to_string(),
    }
}

/// The films whose most recently begun player was drawing subtitles: a sidecar, the film's own
/// track, or the small files this app copied out of it (see `subtitle_filter`).
///
/// What asks is the pin's take-up, and it asks because a pin does not begin a player of its
/// own over a hover's: the `ffplay` a hover began is adopted as it stands, subtitles and all —
/// so a player that was begun *without* them is one a pinned window would keep drawing without
/// them, and the take-up is the moment to preload them for the next relaunch (see
/// `reload_adopted_subtitles`). The
/// list holds only the films whose player is drawing; an absence is the answer that the player
/// last begun for that film is not — which is also the answer for a film no player was begun
/// for at all, and the one the take-up wants for it, because a film with no player up has
/// nothing on screen that is wrong.
static DRAWING_SUBTITLES: Lazy<Mutex<Vec<PathBuf>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// How many films the list holds before it is emptied, the same bound and the same reasoning
/// as the measure lists' own: a film forgotten by the clear is one whose next take-up begins
/// its player again although it was already drawing the subtitles, which is a blink rather
/// than a fault (see `note_player_subtitles`).
const DRAWING_SUBTITLES_MAX_ENTRIES: usize = 64;

/// Write down what the player just begun for this film was handed: subtitles drawn, or none.
///
/// It is asked of at the take-up rather than of the player, which cannot be asked anything
/// once it is running — and it is written on every launch, so what stands for a film is always
/// that film's latest player (see `reload_adopted_subtitles`).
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

/// Whether the player most recently begun for this film was drawing subtitles.
pub(super) fn player_draws_subtitles(path: &Path) -> bool {
    DRAWING_SUBTITLES
        .lock()
        .map(|films| films.iter().any(|held| held == path))
        .unwrap_or(false)
}

/// Whether a hovered film loops, read when a player is started rather than when the
/// setting changes: a preview is a few seconds long, and the next one is played at
/// whatever the setting is by then.
pub(super) fn current_video_loop() -> bool {
    CONFIG
        .lock()
        .map(|cfg| cfg.video_loop)
        .unwrap_or(DEFAULT_VIDEO_LOOP)
}

/// What a *pinned* film does at the end of it — the film's own end-of-file setting, read the
/// way the hover's loop is and at the same moment.
///
/// `Pause` is the film left where it ended, `Loop` the film beginning again, and `Continue`
/// the file the walk takes next — which is the file beside it, or a random film of the
/// folder where the pin's own shuffle says so (see `pin_video_loops` and `pin_walk`).
pub(super) fn current_pin_mode_video_end_of_file() -> PinEndOfFile {
    CONFIG
        .lock()
        .map(|cfg| cfg.pin_mode_video_end_of_file)
        .unwrap_or(DEFAULT_PIN_MODE_VIDEO_END_OF_FILE)
}

/// Whether the film `path` is showing goes round on its own: a hovered film loops where its
/// own loop switch says so, and a pinned one where the pin's end of file is a loop — every
/// other film plays its pass once, and the end of it is what either moves the pin on, steps
/// through the folder, or stops it (see `loop_ended_pinned_player`).
pub(super) fn pin_video_loops(path: &Path) -> bool {
    if pinned() && pinned_path().as_deref() == Some(path) {
        current_pin_mode_video_end_of_file() == PinEndOfFile::Loop
    } else {
        current_video_loop()
    }
}

/// Whether the pinned film `path` is one that stops at the beginning of itself at the end of a pass,
/// on the one road this app can take a *running* player back to its first frame: mpv's pipe.
///
/// `End of File → Pause` is the one end of file that neither begins the pass again nor steps on, and
/// what it does at the end of a pass is what a loop does — take the film back to its first frame
/// down the pipe the player listens on (see `video_loop_tick`) — and then leave it standing there.
///
/// **And the route is part of the question rather than an accident of it.** The routes under mpv are
/// players nothing of this app's can be told once they are going, so the tick's rewind answers one of
/// them by *ending* it and beginning another from zero, playing (see `video_loop_tick`) — a `Pause`
/// that plays the film again, pass after pass, which is the one thing this end of file exists not to
/// do. What those routes do instead is stop the film where it stands when its end arrives, which is a
/// hold of the player rather than a rewind of the film (see `loop_ended_pinned_player`).
///
/// **At the top and not at the end**, which is the whole of what keeps the press that plays it again
/// a clean one. A film held at the top is resumed by that press with a single command, the same
/// resume every other held film already has (see `toggle_pinned_playback`). A film held at its own
/// end has to be taken to the top *by* the press, and a seek written against a player that has
/// stopped at the end of its file is answered by mpv as a restart of the film's whole chain — its
/// own log has the decoder reinitialised and the first frame shown again (`hr-seek, skipping to
/// 0.000000`, `Reinit context to 320x240`, `first video frame after restart shown`, measured in
/// mpv 0.41.0's own log) — and the picture the chain owns goes with it, which is the band showing
/// the desktop for the moment in between. The picture the pin is left showing is the same either
/// way: the frame the press would have put there.
pub(super) fn pin_video_pauses_at_the_top(path: &Path) -> bool {
    pinned()
        && pinned_path().as_deref() == Some(path)
        && current_pin_mode_video_end_of_file() == PinEndOfFile::Pause
        && video_route(path) == VideoRoute::Mpv
}

/// The player a preview holds: the process this app began, or — under test — the id one would
/// have been given.
///
/// The two are one type so that every caller treats them alike, which is what a seam at the
/// launch has to leave alone: the id is what the bookkeeping names the player by (see
/// `note_player_started`), and the handle is what ends it. A test run must begin nothing, so what
/// the seam hands back in place of a process is the noting of one (see `spawn_player`).
///
/// **A noted id can never end a real process, and that is what makes one safe to keep.** Nothing
/// is ever killed by an id alone: `terminate_player_pid` verifies the id still runs the image name
/// it was recorded under before it touches anything (`process_image_matches`), and a Windows
/// process id is always a multiple of four — so an odd stand-in is refused twice over.
pub(super) enum PlayerProcess {
    /// The player this app began.
    #[cfg_attr(test, allow(dead_code))]
    // The test seam notes a player instead of beginning one.
    Started(Child),
    /// The player this app began by hand, with a `STARTUPINFO` that says its window is never to be
    /// shown: the process handle, the id it is booked in under, and the pipe its own loading report
    /// arrives on (see `never_shown`). A `Child` is what a `Command` hands back, and this road has
    /// no `Command`: what a model's viewer is begun with is a show state, which `Command` cannot
    /// carry.
    NeverShown(never_shown::NeverShown),
    /// The resident that serves this hover: an id, and no process of its own — the resident's
    /// process is held in one place, so nothing here is this handle's to end (see `mpv_resident`).
    #[cfg(not(test))]
    Served(u32),
    /// The player a test noted in place of beginning one.
    #[cfg(test)]
    Noted(u32),
}

impl PlayerProcess {
    /// The handle a hover is given for the resident that serves it.
    ///
    /// **What comes back is the same handle every road downstream treats alike**, which is the whole
    /// of what lets a served hover be adopted, promoted, pinned and swept as an ordinary player is: a
    /// test build notes the id, because a test run begins no process (see `spawn_player`).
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

    /// Whether the player has ended, asked of a real handle and of a note alike: a noted player
    /// is not a process and never ends, which is what a caller waiting on one expects.
    pub(super) fn try_wait(&mut self) -> std::io::Result<Option<std::process::ExitStatus>> {
        match self {
            Self::Started(child) => child.try_wait(),
            Self::NeverShown(begun) => begun.try_wait(),
            // The resident holds its own process, and it is the one that says when that has gone.
            #[cfg(not(test))]
            Self::Served(_) => Ok(None),
            #[cfg(test)]
            Self::Noted(_) => Ok(None),
        }
    }

    /// The pipe the player's own log lines arrive on, where a real player was begun with one.
    ///
    /// It is handed over once and read by a thread of its own (see `player_logs`), which is the
    /// only reader the pipe has: a player whose log nobody empties is a player blocked on a full
    /// buffer. A noted player — the test seam's — has no process and so no pipe, and a hover's
    /// resident serves its files in turn rather than one being begun for each.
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

    /// The pipe a hand-begun viewer's own loading report arrives on, where this app made one for it.
    ///
    /// It is the same contract as `take_log_stream` — handed over once, read by a thread of its own
    /// (see `f3d_load`) — and it is a pipe of this app's rather than a `ChildStdout`, because the
    /// launch that makes it is not a `Command`'s (see `never_shown`).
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

    /// The handle a started player is held by, where this app has one: a real process of its own.
    ///
    /// A noted player and a resident have none — the resident's process is held in one place, and a
    /// note is not a process — so every question about a handle is answered `None` for them rather
    /// than by reaching for a process this handle does not own.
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

    /// Whether the player is gone, asked with a wait of nothing — the one observation a kill can make
    /// without paying for it.
    ///
    /// **The teardown of a player is a kill and nothing else** (see `kill_player_process`), so nothing
    /// in the app ever learns whether the process it killed was gone by the time the kill returned.
    /// A player that is still standing holds what it held — an audio endpoint among it — and a second
    /// player begun a moment later has to get past it, which is one of the two roads a film can come
    /// up with no session. `None` is a player this app holds no handle to, which is a player the
    /// question cannot be asked about at all.
    pub(super) fn exit_confirmed(&self) -> Option<bool> {
        let handle = self.handle()?;
        // SAFETY: the handle is the process this app started and has not closed, and a wait of zero
        // milliseconds only reads whether it has signalled.
        Some(unsafe { WaitForSingleObject(handle, 0) } == WAIT_OBJECT_0)
    }

    /// The pipe the player's own error lines arrive on, where a traced launch gave it one.
    ///
    /// Only FFmpeg's player is given a stream to complain on, and only where the playback trace asked
    /// for it: mpv says everything it has to say on its standard output, which is already drained (see
    /// `player_logs` and `take_log_stream`).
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

    /// End the player, where there is one to end.
    pub(super) fn kill(&mut self) -> std::io::Result<()> {
        match self {
            Self::Started(child) => child.kill(),
            Self::NeverShown(begun) => begun.kill(),
            // A served hover's film is stopped on the resident and never ended with it (see
            // `mpv_resident::finish`, which is the road this arm is never reached from).
            #[cfg(not(test))]
            Self::Served(_) => Ok(()),
            #[cfg(test)]
            Self::Noted(_) => Ok(()),
        }
    }
}

/// Begin the player a launch built its command for, or — under test — note that one would have
/// been begun and begin nothing.
///
/// The one place the two builds differ, and it is a compile-time branch rather than a runtime
/// check: the release build spawns, and the test build hands back an id no process holds, so the
/// release binary carries no part of the test arm. What the noting leaves out is the process and
/// nothing else — the launch books the player in through `note_player_started` all the same.
#[cfg(not(test))]
pub(super) fn spawn_player(command: &mut std::process::Command) -> Option<PlayerProcess> {
    // **The window in front before the player exists is the window its window must not keep.** A
    // player's window is created activated and only styled afterwards, so it takes the keyboard from
    // whatever had it and nothing would give it back (see `pin_lifecycle::note_the_foreground_before_a_player`).
    pin_lifecycle::note_the_foreground_before_a_player();
    // A sweep is owed the moment a player may exist: set before the process is begun so the
    // Explorer hook cannot read the run as having no player while a spawn is in flight.
    crate::app::seam::publish_a_player_may_be_running(true);
    let spawned = command.spawn().ok().map(PlayerProcess::Started);
    if spawned.is_none() {
        refresh_a_player_may_be_running();
    }
    spawned
}

/// Whether the test build spawns a real player where a test asks it to, the way the mpv pipe
/// writes to a real one where one does (see `WRITE_TO_A_REAL_PIPE`): the noting above is what
/// keeps every other test off the desktop, and a loop that watches real windows come and go is
/// the one test that cannot run on noted ones.
#[cfg(test)]
static SPAWN_REAL_PLAYER: AtomicBool = AtomicBool::new(false);

/// Begin real players until told otherwise, or note them again. Only a loop watching real
/// windows sets this; every other test inherits noted players, which begin nothing, show
/// nothing and can never end a real process (see `spawn_player`).
#[cfg(test)]
pub(super) fn spawn_real_player(real: bool) {
    SPAWN_REAL_PLAYER.store(real, Ordering::SeqCst);
}

/// The test build's launch: note a player instead of beginning one (see `spawn_player`).
#[cfg(test)]
pub(super) fn spawn_player(command: &mut std::process::Command) -> Option<PlayerProcess> {
    note_the_command(command);
    if SPAWN_REAL_PLAYER.load(Ordering::Acquire) {
        pin_lifecycle::note_the_foreground_before_a_player();
        return command.spawn().ok().map(PlayerProcess::Started);
    }
    Some(PlayerProcess::Noted(next_noted_pid()))
}

/// Begin a player whose window is **never shown by the program that makes it**, or — under test —
/// note that one would have been begun and begin nothing (see `never_shown`).
///
/// It is the same contract `spawn_player` has, and the same compile-time split: the release build
/// begins a process by hand so that the `STARTUPINFO` it is given says the window is hidden from its
/// first instruction, and the test build records the command the launch built and begins nothing —
/// what a test reads back is the launch itself, as it is for every other player.
#[cfg(not(test))]
pub(super) fn spawn_a_player_never_shown(
    command: &mut std::process::Command,
) -> Option<PlayerProcess> {
    // Nothing of the foreground is noted here: a window that is never shown cannot take it, and
    // what that note is for is giving back a keyboard a player's own window took (see `spawn_player`).
    crate::app::seam::publish_a_player_may_be_running(true);
    let spawned = never_shown::spawn(command).map(PlayerProcess::NeverShown);
    if spawned.is_none() {
        refresh_a_player_may_be_running();
    }
    spawned
}

/// The test build's hand-launch: note the command and begin nothing (see `spawn_a_player_never_shown`).
#[cfg(test)]
pub(super) fn spawn_a_player_never_shown(
    command: &mut std::process::Command,
) -> Option<PlayerProcess> {
    note_the_command(command);
    Some(PlayerProcess::Noted(next_noted_pid()))
}

/// Record what a test launch asked for, before nothing is begun: the program, the arguments and
/// the environment the production launch builds (see `LAST_SPAWNED_COMMAND`).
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

/// The last command a test launch handed the seam, so a test can read the flags and environment
/// the production launch builds (see `spawn_player`).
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

/// The id a noted player carries, one apart from the last.
///
/// An odd number, which no Windows process id ever is — they are multiples of four — so a noted
/// id names no real process even before the image-name check refuses it (see `PlayerProcess`).
#[cfg(test)]
fn next_noted_pid() -> u32 {
    static NEXT: AtomicU32 = AtomicU32::new(u32::MAX);
    NEXT.fetch_sub(2, Ordering::Relaxed)
}

/// The place a player's window is begun at: the box the caller asked for, or — while the pin is a
/// bubble — the same box moved off the desktop altogether.
///
/// **A player puts its window up the moment it has one, and that is not a window anybody wants
/// behind a bubble.** The picture a bubble shows is painted by this app out of frames read beside
/// the player (see `bubble_stream`), so the player's own window is wanted nowhere on the screen
/// until the pin is put back up — and a window that appears where the pin's band was is a black
/// rectangle over the desktop, because a window that has just been shown has drawn nothing yet.
/// Hiding it once it exists is a frame too late, which is what the monitor thread's hide is and
/// what the eye catches (see `apply_noactivate_to_hwnd`).
///
/// So a player begun while the pin is collapsed is begun *off* the desktop instead of being hidden
/// afterwards: `SM_XVIRTUALSCREEN` is the leftmost edge the desktop has, so a window of this width
/// entirely beyond it is over no display at all. The *size* is deliberately kept and only the
/// place moved — a player renders at the size it was begun at, so a window begun at nothing would
/// come back up as a film scaled to nothing — and the restore places it at the band in its own
/// tick rather than a tick later (see `restore_pin`, which places its siblings as it puts the
/// window up).
///
/// What this is not is a rule about hovers: a hover has no pin to be a bubble of, so its player is
/// begun at the box its preview was laid out at, where it is the picture and is wanted.
pub(super) fn bubble_players_box(x: i32, y: i32, width: i32) -> (i32, i32) {
    if !(pinned() && pin_is_collapsed()) {
        return (x, y);
    }

    let left = unsafe { GetSystemMetrics(SM_XVIRTUALSCREEN) };
    let right_of_the_desktop = left - width.max(1) - 1;
    (right_of_the_desktop, y)
}

/// The filter chain FFmpeg's player is begun with, from the geometry the probe measured: the crop
/// the picture is cut from where it settled on one, and the pixels squared where the file's own are
/// not.
///
/// **`setsar=1` on its own does not correct a pixel aspect, it *discards* it** — the renderer is
/// handed a frame whose ratio has been erased, fits it as a square-pixel picture and draws a file
/// that stores 1080 x 1080 through a 9:16 pixel as a square rather than as the portrait film it is.
/// What applies the ratio is a `scale` *to* the displayed shape the box was placed at
/// (`geometry.width/height`), which makes the pixels square and the picture the box's own shape in
/// one step, so the player letterboxes nothing and resamples nothing for a file whose pixels are
/// already square. That shape is what the box is placed at (see `video_box`), so box and picture
/// agree about their shape instead of one approximating the other.
///
/// A file that needs neither a crop nor squaring gets no chain at all — no filter, no resample,
/// which is the argv every ordinary film had before this. A file that was never measured gets
/// nothing either, which is the frame as the file holds it.
fn the_video_chain(measured: Option<&VideoGeometry>) -> Option<String> {
    let geometry = measured?;
    let mut chain: Vec<String> = Vec::new();
    if let Some(crop) = geometry.crop {
        chain.push(format!(
            "crop={}:{}:{}:{}",
            crop.width, crop.height, crop.x, crop.y
        ));
    }
    // Frame pair stays raw and the displayed pair diverges from it only through a pixel aspect,
    // so equal pairs mean square pixels -> scale identical-in/identical-out, a wasted copy (see
    // `probe_video_geometry`).
    if (geometry.width, geometry.height) != (geometry.frame_width, geometry.frame_height) {
        chain.push(format!(
            "scale={}:{},setsar=1",
            geometry.width, geometry.height
        ));
    }

    (!chain.is_empty()).then(|| chain.join(","))
}

/// Start ffplay for video preview, at the level `volume` names and with the film's own measured
/// loudness folded into it where `Normalize` is on for videos (see `normalizing_video`).
///
/// The level is the caller's answer rather than a read of the configuration, because the two
/// callers keep different ones: a preview that is beginning is played at `Volume → Video`, and a
/// pinned one is played at the level its own window is holding — the one the tray named when that
/// pin was taken up, moved by whatever the hand on its volume control has done since, and never
/// written back to the setting (see `PinVolume`). `subtitle` is the same kind of answer for the
/// same reason: it is what a pinned window is remembering, and `None` is what a hover asks for
/// (see `next_subtitle`).
///
/// `hold` is the handover's own launch: a player begun **standing** on the frame another player is
/// showing, which is what a pin taken up from a hover begins (see
/// `pin_playback::begin_the_pinned_film_at_the_hovers_frame`). It is mpv's to answer and no other
/// route's — FFmpeg's player has neither a pause to begin in nor an exact seek, and no take-up of a
/// hover's film reaches that route (see `pin_film_host::the_film_is_shown_in_a_host`).
///
/// `kind` is the kind being launched where the caller knows it before the media slot is written —
/// a swap names the incoming file's own kind, whose host question must not read the emptied slot
/// (see `swap_pinned_media`) — and `None` asks the media on screen.
#[allow(clippy::too_many_arguments)] // Each one is a fact about the launch, and a struct of them would be a type for one call.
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

/// Begin the same film for a hover — the launch Explorer's pointer causes, and the one road where a
/// player must take nothing of the listing's.
///
/// **What it must not take is the foreground, and that is asked of the player's own environment
/// rather than of `STARTUPINFO`, and the answer is a measurement.** ffplay's SDL window ignores
/// `STARTUPINFO.wShowWindow` — begun at
/// `SW_SHOWNOACTIVATE` it still came up activated, `GetWindowPlacement().showCmd` reading 1, as it
/// did from a plain shell launch — while SDL's own hint is honoured: with
/// `SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN` in the child's environment the window is shown unactivated
/// and whatever had the foreground keeps it (see the FFmpeg route in `start_video_playback_where`).
///
/// mpv is given two asks instead, and they are two because neither is enough alone: it ignores the
/// same show style, so the window its own `ShowWindow` puts up is an activation whatever the command
/// line says — and `--focus-on=never` on its own was measured to activate it all the same, for
/// exactly that reason. So an mpv film is told not to focus where this build can be told (see
/// `video_launch::the_focus_on_support`, asked once), *and* its window is handed to the monitor to
/// be given `WS_EX_NOACTIVATE` the moment it exists and before it is shown (see
/// `ffplay_window::note_a_player_about_to_show`).
///
/// **A pin's player is given the same three asks as a hover's** (see `start_video_playback`): a film
/// begun for a pin is a window under the pin's own, so a launch that activates itself takes the front
/// off the listing or the browser the user is in and gives it to a window the pin then makes
/// invisible, bottom of the z-order and unclickable. What the pin relies on is its *own* window taking
/// the front on a press (see `pin_take_focus`) — never its player's, which carries `WS_EX_NOACTIVATE`
/// from the moment it has a window.
#[allow(clippy::too_many_arguments)] // The launch's facts, passed through unchanged.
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

/// Begin the same film again on the ordinary top-level road, with no host: the one fallback a
/// hover whose hosted player never drew is given (see `event_loop`'s video wait).
#[allow(clippy::too_many_arguments)] // The launch's facts, passed through unchanged.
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

#[allow(clippy::too_many_arguments)] // Each one is a fact about the launch, and a struct of them would be a type for one call.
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

    // Which player this file is begun with, asked here rather than left to the caller because
    // what a player is told is this function's whole business: the two routes' command lines have
    // nothing in common but the file (see `video_route`).
    let route = video_route(path);

    // **And where its window goes is asked before either route is, because it is the same question
    // for both** (see `bubble_players_box`).
    let (x, y) = bubble_players_box(x, y, width);

    // **A model is drawn by f3d's own window rather than by either player below**, and the box,
    // the host road and the no-activate ask are this function's while nothing else of a film's
    // launch is: the file, the box it stands in and whether it is a hover's or a pin's are the
    // whole of the launch (see `f3d_player`).
    if kind == Some(MediaType::Model) {
        return f3d_player::launch(
            path,
            (x, y, x + width, y + height),
            kind,
            allow_the_hover_host,
            for_a_hover,
        );
    }

    // The soundtrack's own measured gain, where `Normalize` is on for videos and one has been
    // measured. It is read here rather than below because both routes want it, and on the same
    // terms: a film nothing has measured is played as the file holds it, and what measures it is a
    // read on a thread of its own — the hover after this one is the one that hears it (see
    // `spawn_gain_scan`). A muted film asks for nothing, so nothing is measured for one either.
    let gain = if volume == 0 || !normalizing_video() {
        None
    } else {
        match audio_track::gain(path) {
            // A gain of one is a gain, not the absence of one: a soundtrack already standing at
            // the target is played through the filter like every other measured file.
            Some(gain) => Some(gain),
            None => {
                spawn_gain_scan(path);
                None
            }
        }
    };

    // **The one line a traced launch begins with**: which engine, which kind of file, the level the
    // launch resolved to and the form that level took (see `playback_trace` and
    // `video_launch::AudioForm`). It is written here, before either route's command line exists,
    // because what it records is the decision — and it is the decision, not the player, that the two
    // roads to a silent film differ in. What the *player* did with it is a second line, read off the
    // player itself (see `playback_trace::watch_the_engine`).
    //
    // Every route that has a player is named here: mpv is the arm above, and everything that reaches
    // the command below is FFmpeg's player — the media engine's route never gets this far, so there is
    // no third engine to name.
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

        // **A film begun at a level is watched until it has a sound**, on either road (see
        // `audio_guard`). The launch is the one moment a guard is armed, so a player is watched once
        // and a player this app did not begin is nobody's to heal: a hover's ladder is the in-place
        // rungs and nothing else, and a film the level gave no track is left exactly as it was.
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

    // Use ffplay for video playback - borderless, positioned at preview location
    let mut cmd = engine_processes::hidden_command(
        codecs::ffplay_program().unwrap_or_else(|| PathBuf::from("ffplay")),
    );

    // **Where this film's picture is drawn, before the command is built.** FFmpeg's player has no
    // switch that names a window and SDL has no embed one on Windows, so it makes a window of its
    // own and the host shows it through the Shell's thumbnail — the road mpv's film is on, and the
    // only one a resize can be cheap on (see `pin_film_thumbnail`). A film kept for a host is born
    // **on the desktop and at its own size**: a source the Shell does not compose has no picture to
    // draw, and the one placement asks the window for no box it was not already born with.
    //
    // **`-noborder` is passed on every launch.** It costs the player nothing now — the source is
    // never asked to resize again — and it is what makes the window's box and its client the same
    // rectangle, which is the rectangle the crop is cut from (see `pin_film_thumbnail`).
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

    // **What the film is presented through, on every launch.** The composed renderer, and the reason
    // it is Direct3D 9 rather than Direct3D 11 is the whole of this app's answer to the panel
    // flickering over a pinned film (see `the_renderer_a_film_is_begun_with`).
    cmd.env("SDL_RENDER_DRIVER", the_renderer_a_film_is_begun_with());

    // **And vsync off on every FFmpeg launch.** The composed present is a blt into the window's
    // surface rather than a swap the display waits for, so SDL's `PRESENTVSYNC` would tie ffplay's
    // loop to the panel's blank and gain nothing by it: the film's own frames are what pace it here,
    // and a composed window cannot drag the panel's rate along with them (see
    // `the_renderer_a_film_is_begun_with`). Unchanged from what every previous launch was given.
    cmd.env("SDL_RENDER_VSYNC", "0");

    // **And a player that must not take the foreground is shown without being activated** — the one
    // ask that keeps a preview from taking the foreground off the listing (or the browser) it was
    // begun from, and what a pin's own player is given for the same reason: a pin has no front to
    // give, and the window a launch activates is made invisible and unclickable a moment later (see
    // `start_hover_video_playback` and `pin_lifecycle::give_the_foreground_back_from`). Which of the
    // two ways of asking works is measured rather than assumed, and it is this one: a
    // `STARTUPINFO.wShowWindow` of `SW_SHOWNOACTIVATE` is ignored by ffplay's SDL window (`showCmd`
    // 1, still activated), while this hint is honoured and leaves the foreground where it was.
    if must_not_activate {
        cmd.env("SDL_WINDOW_NO_ACTIVATION_WHEN_SHOWN", "1");
    }

    // **And no `-hwaccel`, which is not an oversight.** It names a *device* rather than asking
    // for a decoder, and ffplay brings its Vulkan renderer up the moment the flag is present:
    // measured on this machine, every candidate device dies of an access violation in the graphics
    // driver with no picture at all, where the same launch without the flag plays through in
    // software. So hardware decode is mpv's switch alone and FFmpeg's player decodes on a core
    // (see `video_hw_accel_wanted`).

    // The two forms the launch can take, spelled the way FFmpeg's player spells them (see
    // `video_launch::AudioForm`, which is the one rule mpv's arguments are read from too): FFmpeg's
    // player is never given `-an` — its track is always there — and the filter it is given is the
    // soundtrack's own measured gain where `Normalize` is on for videos and one has been measured.
    // The app's level is put on the session Windows gives the player (see
    // `audio_session::ask_the_mixer`).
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

    // The geometry is read from the cache and never probed for here: this runs on the
    // preview thread, which is the one thread that must not wait for two external
    // processes — and by the time a player is started for a hover, the probe that sized
    // that hover has already answered (see `probe_video_geometry`). A file whose answer is
    // that there is nothing to measure gets no filter at all, which is the frame as the
    // file holds it.
    //
    // **The sidecar is read out of this same answer rather than out of a lookup of its own, and
    // that is what keeps this thread off the film's folder.** Finding it is a `read_dir` of that
    // folder (`video_launch::sidecar_for`), and this is inside the launch — so a walk here would be
    // paid again by every seek, resize, volume change and track change. The probe resolves it
    // once per file and version, beside the two processes it already runs (see
    // `probe_video_geometry`), and one lookup here answers both facts the chain needs. The copied
    // subtitle files and the answer that their one pass has failed come out of the same read, for
    // the same reason once more: what the launch draws is the probe's answer, not a second look.
    let measured = match cached_video_geometry(path) {
        Some(ProbedGeometry::Measured(geometry)) => Some(geometry),
        _ => None,
    };

    // **The chain applies the ratio to the pixels at the displayed shape, which is also the shape
    // the box is placed at**: `setsar=1` alone would erase the ratio rather than apply it, so a
    // file whose pixels are not square is scaled to `geometry.width/height` — square pixels and
    // the box's own shape in one step, nothing to letterbox. A film that needs neither a crop nor
    // squaring is given no chain at all, so an ordinary film is begun with no filter and no
    // resample, exactly the argv it had before.
    let vf = the_video_chain(measured.as_ref());

    // The subtitles are drawn into the same filter chain rather than named beside it, because
    // `-sst` is inert on this build: the subtitle stream is demuxed, no subtitle filter is put
    // in the graph, so nothing is drawn whatever track is chosen. What draws is the `subtitles`
    // filter, which initialises libass — and which is appended *after* the crop rather than put in
    // front of it, so the lettering is laid over the cropped picture rather than cropped along
    // with it.
    //
    // Only a small file is ever named — the sidecar beside the film or the copy made out of it —
    // and a track the caller was given chooses which copy, where there is a choice. A file with
    // neither source is a film played without subtitles, which is deliberate and measured: the
    // film's own stream would stream the whole container before a first frame and cost the
    // preview itself (see `video_launch::subtitle_filter`, where that refusal is written out).
    let streams = video_subtitles(path);
    let sidecar = measured
        .as_ref()
        .and_then(|geometry| geometry.sidecar.as_deref());
    let derived = measured
        .as_ref()
        .and_then(|geometry| geometry.derived.as_ref());
    let subtitles = video_launch::subtitle_filter(sidecar, derived, subtitle.or(streams.chosen()));

    // **The copy of this film's own tracks is asked for here, where the film is actually put on
    // screen**, and not by the probe: the pass that makes one is a whole read of the film, so it
    // belongs to a window that is showing it rather than to a hover that may only be passing
    // over. Being asked at the launch is also what gives a dropped copy its second chance:
    // every launch asks again, so a film the user came back to is copied again rather than
    // never (see `subtitle_files::request_extraction`).
    subtitle_files::request_extraction(path, measured.as_ref());

    // What this player is drawn with is written down for the take-up that may adopt it: a pin
    // does not begin a player of its own over a hover's, so a player begun without subtitles
    // is one a pinned window keeps drawing without them until something begins it again — and
    // only the take-up knows it is a pin's player now (see `reload_adopted_subtitles`).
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

    // Where the player is asked to start. A pinned preview's transport bar is the one caller that
    // asks for anything but the beginning: FFmpeg's player can be told nothing once it is running,
    // so a seek is this player ended and another one begun at the second the bar was dragged to.
    //
    // It is written *after* the file rather than before it, and that placement is not a style
    // choice. Measured on FFmpeg 9.0.2: a `-ss` written before the input makes the `subtitles`
    // filter draw nothing at all — the same frame comes back byte-identical with and without it —
    // while the same `-ss` after the input changes the picture. A time-shifted anime release
    // carries its subtitle track offset from the picture, so a seek that moved the video without
    // drawing the track would leave the two disagreeing about where they are, which is the fault
    // the relaunch names the track for in the first place.
    //
    // Moving the seek past the input does not fix the loop, which is why it is not asked to: with
    // the seek on either side, `-loop 0` wraps the player back to *the seek* rather than to the
    // beginning, so an eight-second film begun at six plays its last two and a half seconds for
    // ever. The loop is therefore taken away from a player that was seeked and given by this app
    // instead (see `video_launch::loop_is_ours` and `video_loop_tick`).
    let seeked = start > 0.0;

    // Whether the film goes round on its own, read here, at the launch, for the reason
    // the volume beside it is: a film already playing was launched with the answer that
    // stood then and is kept playing with it (see `pin_video_loops`).
    let loop_ = pin_video_loops(path);

    // `-loop 0` is asked for only where it is right. A player begun at the beginning wraps to the
    // beginning by itself and so never reaches its own end, which is what keeps a hover — which
    // begins at zero — from closing its own preview by reaching the last frame of the file.
    // And only where the end of file says the film goes round: a film that is not to be looped plays
    // its pass once, and its exit is what the pin's end answers — with a pass begun again, the
    // next file, or nothing, as the end of file says (see `loop_ended_pinned_player`).
    if !video_launch::loop_is_ours(seeked) && loop_ {
        cmd.args(["-loop", "0"]);
    }

    // Which subtitle track, where there is a choice to have made. It is threaded into the filter
    // above rather than named beside the command, because on this build nothing beside the command
    // draws anything (see `video_launch::subtitle_filter`); it is written down by the pin that
    // remembers it rather than by the player, which reports nothing about what it did with the
    // number (see `PinTransport::subtitle`).
    //
    // The index is the specifier's own: FFmpeg counts subtitle streams from zero among themselves,
    // so `s:0` is the first subtitle stream whatever the video and audio streams around it happen
    // to be numbered — which is also the numbering a next-track press walks in, and the one
    // `si=` is given in (see `next_subtitle`).

    // **The film's own size, where it is kept for a host**: the one placement the road makes is then
    // the box the player was born at, and nothing of the source is resized under the Shell (see
    // `pin_film_thumbnail::the_one_placement`). A film drawn over the preview is the preview's box.
    // It is the mpv road's own answer and asked of the same one function, so the two engines are born
    // at the same box and neither can drift from the placement that follows (see
    // `pin_film_thumbnail::the_box_a_source_is_born_at`).
    let (asked_width, asked_height) = pin_film_thumbnail::the_box_a_source_is_born_at(
        path,
        kept_for_a_host,
        (x, y, width.max(1), height.max(1)),
    );
    let width_arg = asked_width.to_string();
    let height_arg = asked_height.to_string();
    // **A film kept for a host is begun where no display is, and its size is the film's own.**
    //
    // **The size is not the artifact; the *place* the player shows it at is.** FFmpeg's player shows
    // its own window the moment it has configured its output — 250–340ms into a launch, measured, at
    // the film's own size — and this app cannot reach it before that through `STARTUPINFO`
    // (`SW_HIDE` is ignored by SDL) or through layering (`WS_EX_LAYERED` at alpha 1 is taken on a
    // window nobody has shown and reads back as nothing, so the window is drawn at full opacity
    // anyway). What it can do is choose where the window is born: begun at `OFF_THE_SCREEN`, the
    // window its player shows is a window of no display's, and the one move later puts it on the box
    // the one placement names — after the source has been adopted and has drawn (see
    // `pin_film_thumbnail::adopt_the_source`).
    //
    // **The film is still born at its own size, and that is deliberate** (see
    // `pin_film_thumbnail::the_box_a_source_is_born_at`): the picture is never pixelated by being
    // drawn smaller than it is, and no resize happens under the Shell afterwards. Parking changes
    // where the window stands and nothing about what it is. The one clamp the box gets is the work
    // area of the display the film is watched on, exactly as before.
    let (left_arg, top_arg) = if kept_for_a_host {
        let (parked_x, parked_y) = pin_film_thumbnail::the_source_launch_origin((x, y));
        (parked_x.to_string(), parked_y.to_string())
    } else {
        (x.to_string(), y.to_string())
    };
    // **A stream is piped only where someone reads it, and read wherever it is piped.** That is one
    // decision, taken once below and used for both halves — the way the mpv launch takes it — so an
    // ordinary launch is given `null` and begins no thread, and only a launch with a use for a line is
    // given one. FFmpeg's player is the one engine here whose start leaves no trace at all otherwise:
    // a start that finds no audio device says so on its own error stream, and a stream nobody reads is
    // a film that plays silently with nothing anywhere to say why (see
    // `player_logs::drain_a_players_errors` and `playback_trace`).
    //
    // **`verbose` where the trace asks for a level, because `warning` is not the level a device's own
    // refusal is printed at**: SDL's reason for turning an endpoint down, and FFmpeg's for not
    // initialising what it decoded a soundtrack into, are `verbose` lines — and that one sentence is the
    // whole of what this stream exists for (see `audio_guard`, which matches it).
    //
    // **And `-nostats` beside it, which is the measurement that makes the level safe rather than a
    // preference.** `verbose` turns on FFmpeg's status line, and that line is one stream of
    // `\r`-updated text with no `\n` in it at all: the drain splits on newlines, so it keeps growing
    // that one line until it passes the longest it holds, and from there every line written after it
    // is dropped with it — the device's own sentence included. Measured on the installed ffplay
    // 9.0.2, a two-second run of a test pattern: 57 lone `\r` on the standard error at `verbose` and
    // 56 at `info`, against none at all with `-nostats`, every diagnostic line surviving whole.
    // `-stats` is an ffplay boolean option, so its negation is the switch that turns the one
    // unterminated stream off without touching a level.
    //
    // **A launch a guard alone stands behind keeps `warning`, which is where its own cure is read
    // from**: a warning and an error both end in a newline, the status line is an `info` line and is
    // never reached at that level (measured: one stray `\r` and no status at all), and a run nobody
    // asked for a trace of is handed the argv it had before — the wider level is the trace's, as the
    // wider `--msg-level` is on the other route (see `video_launch::mpv_args`). **A film the guard
    // stands behind is printed at all whether or not a trace is running**, and that is the whole of what
    // makes its one cure reachable: FFmpeg's player has no pipe and can be told nothing, so the only
    // thing that can say its sound never opened is a line on this stream — and `-loglevel quiet`, which
    // an ordinary launch is given, prints no line at all (see `audio_guard`). What an ordinary hover
    // keeps is the quiet level, the null stream and the argv it always had.
    //
    // The child stays windowless either way: `engine_processes::hidden_command` starts it with
    // `CREATE_NO_WINDOW`, so a redirected stream is a pipe and never a console. And the pipe is only
    // safe because it is read: the drain below begins with the player on exactly the launches that were
    // given one, which is the half a stream piped and not read would block the player on.
    let traced = playback_trace::asked();
    let guarded = audio_guard::guarded(video_launch::Engine::Ffplay, for_a_hover, volume);
    // **The one answer both halves are taken from**, so that the stream and its reader cannot come
    // apart: a launch that keeps what a line carries is a launch whose stream is piped, and the drain
    // below is begun on the same launches and no others — and the level and its status switch are that
    // decision's third half, kept in one place for the same reason.
    let drain_the_pipe = traced || guarded;
    let level: &[&str] = match (traced, guarded) {
        (true, _) => &["-nostats", "-loglevel", "verbose"],
        (false, true) => &["-loglevel", "warning"],
        (false, false) => &["-loglevel", "quiet"],
    };
    let cmd = cmd.args([
        "-err_detect",
        "ignore_err", // Ignore header/stream errors
        "-fflags",
        "+genpts+discardcorrupt+igndts", // Handle missing timestamps & corrupt data
        "-framedrop",                    // Drop undecodable frames instead of stalling
        "-noborder",                     // No window border: the box is the client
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
        // **Piped on the launches that are drained below, and on no others** (see `player_logs`): one
        // decision, so no launch holds a stream nobody reads and none begins a thread with nothing to
        // read.
        .stderr(if drain_the_pipe {
            player_logs::a_stream_to_drain()
        } else {
            Stdio::null()
        });

    // The seek is written after the input file rather than before it, which is the whole of why it
    // is written here and not above: a seek written before the input makes the `subtitles` filter
    // draw nothing, and one written after it does not (measured — see the note over the filter
    // chain). A player begun at the beginning is given no `-ss` rather than `-ss 0`, so that
    // nothing is asked for that would be answered with the position it is already at.
    let mut child = match (start > 0.0).then(|| format!("{start:.3}")) {
        Some(second) => spawn_player(child.args(["-ss", &second])),
        None => spawn_player(child),
    };

    // **The pipe the player's own errors arrive on is emptied from here on**, on a thread that ends
    // with the player — the same contract the mpv route's log drain keeps, and for the same reason: a
    // pipe nobody reads fills, and a player blocked on a full pipe stops playing (see `player_logs`).
    // The drain is what lets a device that would not open be noticed at all, and it is begun before the
    // player is booked in below: a line written in the first millisecond of a run must land in a pipe
    // that already has its reader (see `audio_guard`). **A launch given no pipe begins no thread**,
    // which is the same decision's other half rather than a second one.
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
            // FFmpeg's player is given the file's gain in its own `volume` filter and the level at
            // the mixer, so the form a give-up writes is the one this launch handed it (see
            // `video_launch::AudioForm`).
            gain,
            video_launch::Engine::Ffplay,
            for_a_hover,
        );
        // The level goes on the session Windows gave this player, and the player is begun at its own
        // 100% (see `audio_session::ask_the_mixer`).
        audio_session::ask_the_mixer(player.id(), volume);
        // **And what the machine itself thinks this player is doing**, where a trace asks for it: the
        // session it has in Windows' mixer, if any, and the endpoint it landed on (see
        // `audio_session`). FFmpeg's player is read on the same terms as mpv's — a film with no session
        // on one engine and a session on the other is the comparison that makes either answer readable
        // — and the read gates itself on the trace, so a run without the variable begins no thread and
        // calls no COM here.
        audio_session::watch_the_mixer(player.id());
    }

    // After spawning, try to set WS_EX_NOACTIVATE on the player's window
    // to prevent it from stealing focus, and book the player in: its window is the monitor's, its
    // name is what its id is verified as, and its loop — where the loop is this app's to give — is
    // clocked from here (see `note_player_started`).
    if let Some(ref player) = child {
        if must_not_activate {
            note_pin_trace!(
                "spawn no-activate ffplay pid {} road {}",
                player.id(),
                if for_a_hover { "hover" } else { "pin" },
            );
        }
        // The host holds this player and no older one, recorded before the player has a window of
        // its own to adopt: the monitor's wait for that window is a wait for *this* player's (see
        // `host_for_a_hosted_player`). A pin's player is recorded even where the host is still being
        // made, because what the host is to draw is a fact of the launch and not of the order the
        // two windows happen to arrive in.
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

/// Begin an mpv video, in a window of its own over the preview box.
///
/// It is the ffplay launch's own shape — a player spawned and booked in, its window found by pid
/// and styled, its process recorded — with the two things that are mpv's: what it is told (see
/// `video_launch::mpv_args`, where every flag is argued for) and the fact that its loop is always
/// this app's to give. mpv is launched with `--keep-open=yes`, so a film that reaches its end
/// pauses there rather than exiting — and a player that exits is the only thing the tick can see
/// a pass ending by, so nothing would ever begin the film again where the app left the loop to
/// the player (see `video_loop_tick`). It is true of a hover as much as of a pin: the ffplay
/// route's hover loops by FFmpeg's own `-loop 0`, and mpv's is begun again by the tick.
#[allow(clippy::too_many_arguments)] // Each one is a fact about the launch, and a struct of them would be a type for one call.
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
    // The switches are read here, at the launch, for the reason the ffplay route reads its own
    // here: a film already playing was started with the answer that stood then and is kept
    // playing with it (see `video_hw_accel_wanted`, `subtitles_wanted`). The picked mpv is read
    // here for the same reason.
    let chosen = CONFIG
        .lock()
        .map(|config| config.mpv_path.clone())
        .unwrap_or_default();
    let program = video_hw::mpv_program(&chosen, &codecs::mpv_installs())?;

    // The pipe this player is told things on while it runs, named before the process exists and
    // remembered against it once it does, so that a kill drops the name with the player (see
    // `mpv_ipc`).
    let ipc = mpv_ipc::next_pipe_name();

    // **A pin's mpv film is drawn in a window of the player's own**, and the pin's host shows it
    // through the Shell's thumbnail (see `pin_film_thumbnail`); a hover's is either the same picture
    // in its own hover host or, where no host is kept, a window of the desktop's over the preview
    // box. No window of this app's is handed to mpv on any of those roads: the only one this app
    // ever named was the child road's `--wid`, and it is gone.
    let the_pins_film = pin_film_host::the_film_is_shown_in_a_host(path, kind);
    // **A hover's film on this road is a thumbnail of its own**, so that pinning it is the same
    // picture re-cropped into the pin's host rather than a second player begun on a frozen frame
    // (see `hover_film_host` and `pin_playback::adopt_the_hovered_film_in_the_host`). The host is
    // the destination here: what shows the picture is the Shell.
    let hover_destination = allow_the_hover_host
        && !the_pins_film
        && hover_film_host::the_hover_film_is_kept_in_a_host(path);
    let behind_the_host = hover_destination || the_pins_film;

    // **A film kept for a host is born at the size its one placement will ask it for** — the ffplay
    // road's own rule, and the reason is the same on both (see `the_box_a_source_is_born_at`). What
    // it costs a film drawn over the preview is nothing: that one is born at the preview's box and
    // never placed at all. **The size is the probe's, not an argument the player is handed**: mpv
    // answers for its own film only once it has opened it, and by then its window is already drawing.
    let (born_width, born_height) = pin_film_thumbnail::the_box_a_source_is_born_at(
        path,
        behind_the_host,
        (x, y, width, height),
    );

    // **The box is named on the scale of the display mpv's window is created on, which is the
    // primary's** — that is the size Windows scales to the display the film is moved to, and
    // naming it there is the whole of what makes the window the box rather than twice it (see
    // `video_launch::mpv_box_size`, where the measurement behind this is written out). `(0, 0)` is
    // the primary display's own corner, and the primary is the display a player's window is created
    // on whatever box the film is watched in. The box itself is what is written down below and what
    // the tick asserts: only the player's geometry is in the other scale.
    let (asked_width, asked_height) =
        video_launch::mpv_box_size(born_width, born_height, dpi_at(x, y), dpi_at(0, 0));
    // **The source is launched where it will stand rather than wherever mpv would put itself.** mpv
    // shows its own window as soon as it has opened the file — before this app has found the window
    // and adopted it — so a launch at the corner of the box that will show it is a window of mpv's
    // standing under that box for the moment that takes, rather than over a hover's frozen frame on
    // a take-up from one (see `pin_film_thumbnail` and
    // `begin_the_pinned_film_at_the_hovers_frame`). Its *size* is asked for above, at the box the one
    // placement will name, so that nothing of the source is resized under the Shell after its first
    // frame (see `pin_film_thumbnail::the_box_a_source_is_born_at`).
    let (launch_x, launch_y) = if behind_the_host {
        pin_film_thumbnail::the_source_launch_origin((x, y))
    } else {
        (x, y)
    };
    // **The thumbnail road's swapchain is chosen here, per launch** (see `video_launch::mpv_args`):
    // with the knob on the player is asked for the flip model, whose buffers the compositor scales to
    // the window, rather than the bitblt one that presents 1:1. **A source that is made invisible cannot
    // have the flip model at all** — a layered window is not a window DXGI will hand a flip swapchain
    // to — so the invisible road keeps the bitblt swapchain and the line below says the knob was read
    // and overruled, rather than dropping it silently. The line is written so a run says which of the
    // two it was, and whether the source is invisible: an A/B whose flags nobody can read back is a run
    // nobody can compare.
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
    // **A hover's host is made here where the picture is a thumbnail of mpv's own window**: the
    // host is the destination the Shell draws into and not a parent the player draws in (see
    // `pin_film_thumbnail`).
    let hover_host = hover_destination
        .then(|| unsafe {
            hover_film_host::take_up_the_hover_film_host((x, y, x + width, y + height))
        })
        .flatten();

    // **A hover's film is loaded on the warm resident where one stands**, rather than a player begun
    // for it: the file is a `loadfile` down the pipe this app already holds, and what comes back is the
    // same handle every road below treats alike (see `mpv_resident`). Nothing below this block runs
    // for a served hover — no argv, no process, no spawn — and everything downstream of the launch is
    // unchanged: the pid is booked in, its window is placed, and a pin adopts it as it adopts any
    // hover's player.
    //
    // **A served hover is not normalised.** The gain is a launch flag (`--af=lavfi=[volume=…]`) and
    // the resident was begun before this file was known.
    // shortcut: a normalised hover's level is the file's own until the gain can be a per-file ask
    // over the pipe; upgrade when it can.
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
            // **A served film is asked what the resident did with its sound as well**, and the answer
            // belongs to this file rather than to the resident's own start: the level is asked per
            // file down the pipe, so a track the resident was begun without is asked back for the file
            // that wants it (see `mpv_ipc::set_volume` and `playback_trace::watch_the_engine`). **The
            // guard is armed for it on the way out**, by the caller this returns to, which is what makes
            // a serve a new episode of the same pid with a ladder of its own (see `audio_guard::arm`).
            playback_trace::watch_the_engine(pid, volume);
            return Some(served.player);
        }
    }

    // **A player that must not take the foreground is asked not to, where this build can be asked at
    // all**, and that is a measurement rather than an assumption: `--focus-on=never` is the current
    // spelling and `--focus-on-open=no` the older one, and whether the installed mpv parses either is
    // the one question the app asks it once, off this road (see `video_launch::the_focus_on_support`
    // and `hover_focus_switch`, which is the whole of what the launch reads). **A pin's player is
    // asked the same thing**: the front a pin asks for is its own window's, on a press, and a player
    // that activates itself takes the front off the listing the click was made in (see
    // `pin_lifecycle::a_hand_back_goes_to`).
    // **A traced launch is the only one given the player's own log and a stream to write it on**,
    // and an ordinary one is exactly the launch this app has always made: `null` on every stream, no
    // thread, and no terminal flags in the argv (see `playback_trace` and `video_launch::mpv_args`).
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

    // **The level a traced launch reads its player's own lines at came in with `mpv_args`'
    // arguments** — `--msg-level=all=warn,ao=v,audio=v`, where the two widened modules are argued for
    // (see `mpv_args`) — and it is written once: a second `--msg-level` here would only be a second
    // spelling of one decision, and a run without the trace is handed neither.

    let mut command = engine_processes::hidden_command(program);
    command
        .args(args)
        .stdin(Stdio::null())
        // **The player's own log lines, and only where a trace asks for them** (see
        // `video_launch::mpv_args`, where `--terminal=yes` is argued for and the measurement that
        // puts them on the standard output is written down). A pipe nobody empties would block the
        // player on a full buffer, so the draining thread begins with the player below (see
        // `player_logs`). An untraced launch is given a null stream and no thread at all.
        .stdout(if traced {
            player_logs::a_stream_to_drain()
        } else {
            Stdio::null()
        })
        .stderr(Stdio::null());

    // **A pin that steps from one film to the next holds the topmost band for the swap.** The
    // outgoing picture is what the pin is showing while this player opens its file, and a pin that
    // is not Always On Top is an ordinary window: a program raised over it in that gap covers the
    // picture the step exists to keep. The hold is taken before the player exists and given back
    // when the source it makes has taken the picture over (see `PIN_STEP_BAND_HELD`). A pin's
    // first film has no picture standing to keep, and an Always On Top pin's band is the setting's.
    if the_pins_film
        && !pin_always_on_top()
        && (pin_film_host::the_host_is_drawing() || pin_film_host::the_cover_stands())
    {
        unsafe { pin_lifecycle::hold_the_band_for_the_step() };
    }

    let mut child = match spawn_player(&mut command) {
        Some(child) => child,
        None => {
            // A player that never came up is no picture to take the band over: the hold is over
            // and the pin goes back to the band the setting gives it.
            if the_pins_film {
                unsafe { pin_lifecycle::give_the_step_band_back() };
            }
            return None;
        }
    };
    // **And the player's window is handed to the monitor to be styled before it is shown**, which is
    // the other half of the same ask: `--focus-on=never` stops mpv *choosing* to focus, and the show
    // itself is still an activation of a window that does not carry `WS_EX_NOACTIVATE` yet (see
    // `ffplay_window::note_a_player_about_to_show`). A pin's player is noted for it too — the window
    // that must not take the front is the same window whichever road began it.
    if must_not_activate {
        ffplay_window::note_a_player_about_to_show(child.id(), for_a_hover);
    }

    // **The host holds this player and no older one**, recorded before the player has a window of
    // its own in there: the wait for the film's first frame is a wait for this player's child and
    // not the last film's, which is what the pid beside the host is for (see `pin_film_host` and
    // `hover_film_host`).
    if the_pins_film {
        pin_film_host::note_hosted_player(child.id(), Some(path));
    } else if hover_host.is_some() {
        hover_film_host::note_hover_film_host_player(child.id(), path);
    }
    // The pipe the player is told on, and the one thing a later command has to know about the
    // launch: whether it gave the player any audio at all (see `mpv_launched_without_audio`,
    // `mpv_ipc::remember_pipe` and `set_volume`).
    mpv_ipc::remember_pipe(
        child.id(),
        &ipc,
        video_launch::mpv_launched_without_audio(volume),
    );

    // **And the pipe its own log is read off is emptied from here on, where a trace asked for
    // one**, on a thread that ends with the player (see `player_logs`): what the player says about
    // an audio device that would not open is the half of a silent film only it can describe (see
    // `playback_trace`). An untraced launch has no pipe to empty and begins no thread.
    if traced {
        if let Some(stream) = child.take_log_stream() {
            player_logs::drain_a_player_log(stream, child.id());
        }
    }

    // **And what the player itself did with the sound, where a trace asks for it.** The launch's line
    // says what was asked of it; only the player can say what it got, and the answer is read on a
    // thread of its own because a player that has only just been begun has no pipe yet (see
    // `playback_trace::watch_the_engine`).
    playback_trace::watch_the_engine(child.id(), volume);

    // **A player begun for a pin is told the pin's own answer about the topmost band before it has
    // drawn anything.** `--ontop` is the launch's flag for a hover's window, and a pin that does
    // not hold the front wants the opposite of it: asking here rather than at the launch's
    // arguments is what keeps one command line for both, and the pipe is already remembered so the
    // ask is on the player this app holds (see `mpv_ipc::set_ontop`).
    if pinned() && !pin_holds_the_front() {
        let _ = mpv_ipc::set_ontop(child.id(), false);
    }

    // **mpv picks its own tracks, so "was it asked for subtitles" is the honest answer here** —
    // and it is the answer the take-up is asked for: a pin adopts a hover's player rather than
    // beginning one of its own, and this list is what says whether the player it adopted is
    // drawing what the user asked for (see `reload_adopted_subtitles`). On the ffplay route the
    // same fact is whether a filter was named, because nothing else there can draw a subtitle.
    note_player_subtitles(path, subtitles_wanted());

    note_player_started(
        MPV_IMAGE_NAME,
        path,
        &child,
        (x, y, x + width, y + height),
        start,
        // mpv's loop is always this app's to give — it pauses on its last frame rather than
        // exiting — so the clock is kept for every film mpv is begun with, whatever the end of file says
        // at the launch: the end of file is asked when the end comes, which is the only way a film the
        // *hover* played once can be looped by the pin it becomes (see `video_loop_action`).
        true,
    );

    Some(child)
}

/// Book in a player this app has just begun, whichever engine it is.
///
/// The four things are the same four for both players, which is why they are one function: the
/// window is the monitor's to keep in step, the image name is written down beside the id so that
/// what a sweep or a retire verifies before a kill is the player actually begun (see
/// `note_player_process`), the process is recorded for the run that never gets to end it —
/// recorded as the player rather than as an engine, because what ends a player is its hover
/// ending, and a tier being let go of is not its to receive (see `engine_processes`) — and the
/// loop is clocked from here, where the loop is this app's to give rather than the player's own.
///
/// **`our_loop` is whether the loop of this player is this app's to give, and not whether it is
/// going round.** The end of file is read at the tick instead, which is what lets a film begun for a hover
/// be looped — or stopped — by the pin it becomes: mpv is begun once and kept, while FFmpeg's
/// player wraps to the beginning by itself only where it was begun at one, so that half stays a
/// fact of the launch (see `loop_is_ours` and `pin_video_loops`).
///
/// The clock starts at the second the player was actually begun at and not at the moment the
/// process appeared: the header is read before the window is up, and a film of a few hundred
/// megabytes spends a good part of a second in there. The box goes in beside it because a rewind
/// is a relaunch, and a relaunch has to be told where to put its window — the film is not drawn
/// into a surface of this app's, so the replacement's window has to be placed rather than laid
/// out (see `video_loop_action`).
///
/// **A model is booked in through here too**, with no loop and no second of its own: f3d draws a
/// scene that stands still, and the window, the image name and the record of the process are the
/// whole of what a viewer owes the rest of this app (see `f3d_player`).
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

/// A player that has been started and has not put its window up yet.
///
/// A video's preview is the player's own window, and a player is a process: what stands
/// in for the video until that window is there is the waiting spinner, at the pointer it
/// is shown at for every other kind of wait, and the media the player was started for is
/// held here until it is. Holding it here rather than in `CURRENT_MEDIA` is what keeps
/// the spinner on screen: the frame the player will play into would otherwise be what
/// this app's window is showing, and a video's window is the one the player draws.
pub(super) struct VideoStart {
    /// The frame the player plays into, with the process it was started for.
    pub(super) media: MediaData,
    pub(super) path: PathBuf,
    pub(super) pid: u32,
    pub(super) started: Instant,
    /// Whether this player was begun for the hover's own host, and so is drawn there rather than
    /// over the preview box (see `hover_film_host`).
    pub(super) hosted: bool,
    /// Whether the one top-level fallback has already been spent for this hover: a player kept for
    /// a host that never draws is begun again once without one, and a second failure is abandoned.
    pub(super) fell_back: bool,
}

/// A video the media engine plays whose preview is up but has no frame of the file in it
/// yet, and what is needed to put that preview up once there is one.
///
/// A preview of a video is loaded with a placeholder frame — the frame the engine's own
/// frames land in rather than a picture of anything (see `take_native_video_frame`) — and
/// the engine is asked to play rather than made to: `Load` and `Play` answer before the
/// engine has read the file's header, so a load lands with a placeholder that nothing has
/// been drawn into yet, and the first frame arrives on a tick of its own.
///
/// Opening the window on that placeholder is what is seen as a flash of the backdrop at
/// the start of a hover, and it is not a transparency that could be drawn round: the frame
/// the engine's frames land in is zeroed, and a frame read out of it and forced opaque is
/// an opaque black rectangle — the backdrop flash in a harder form. So nothing is read from
/// it until the engine reports a frame of its own (see `video_player::Session::copy_into`),
/// and the install holds the window back for that report instead. What it is held with is
/// the arrival of the first frame the engine hands over.
#[derive(Clone, Copy)]
pub(super) struct FirstFrameWait {
    /// The hover that held the preview back. A newer hover installs its own media and puts
    /// its own window up, and this is not what reveals that one.
    pub(super) generation: u64,
    /// The hide count the install was under (see `HIDDEN_EPOCH`): a hide since is the
    /// pointer having left the file, and no window is put up for a hover that has gone.
    pub(super) epoch: u64,
    /// Where this hover laid the preview out, which is where the frame is painted: while
    /// the wait is outstanding the window is the wait's own — the spinner's box at the
    /// pointer, or whatever the hover before this one left on screen.
    pub(super) pos: (i32, i32),
}

/// Where this tick puts a held-back preview's first frame up, when this tick is the one it
/// comes up on — and `None` for every tick that is not, including a tick with no wait at all.
///
/// The tick a video's first frame lands on is the only tick with two painters pointed at it.
/// The tick's own answers `needs_repaint`, because a frame was taken; the reveal's answers
/// because the frame is the thing the window was being held back for. They compose the same
/// frame into the same surface, so one of them is a whole frame of copying and a whole hand-off
/// to the compositor for a window nobody can tell the difference of — and at the size of a 4K
/// display that is thirty megabytes copied twice, once a hover.
///
/// The reveal's is the one kept, and not for the saving. It paints at the box this hover was
/// laid out at, and for as long as the wait was outstanding the window was the wait's own: the
/// spinner's box at the pointer, or whatever the hover before this one left on screen. A paint
/// at the window's own rectangle would be at neither place, and the reveal would correct it —
/// which is what a duplicate paint costs besides the copying.
///
/// Everything that can mean *not this tick* is asked here rather than left to the arm that
/// acts on the answer, and the four are the whole of it. A newer generation is a hover that
/// installed its own media since, which this one does not reveal. A hide count that has moved
/// is the pointer having left the file, and no window is put up for a hover that has gone (see
/// `HIDDEN_EPOCH`). A pin up is a window that is the pin's window now, painted by the pin's
/// own painter, which is what the tick's paint will have done. And no frame in hand is a wait
/// that simply goes on. Anything else that can change what a paint would put on screen — the
/// window being moved or resized, another preview installed over it, the surface being rebuilt
/// at a new size — reaches a paint through a tick that sets `needs_repaint` or through the arm
/// that reveals, and neither is answered by this question.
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

/// How long a player is given to put its window up before the wait for it is given up
/// on: a player that has not by then is one that will not, and a spinner that never ends
/// is worse than the desktop it leaves behind.
pub(super) const VIDEO_START_WAIT_SECS: u64 = 10;

/// Whether a hovered player that was begun into the app's host is owed the one top-level
/// relaunch, rather than being abandoned: it is still alive and never drew, and the fallback has
/// not already been spent on this hover (see `restart_hover_video_without_a_host`).
pub(super) fn the_hover_host_fallback_is_owed(hosted: bool, fell_back: bool, alive: bool) -> bool {
    hosted && !fell_back && alive
}

/// How the wait for a player stands: whether the video is on screen now, whether the
/// wait is over some other way, or whether the player is still starting.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PlayerWait {
    /// The player's window is up: what is on screen is the video from here, and the media
    /// it was started for is the preview.
    Arrived,
    /// The player is not coming: it died, its hover moved on, or it has taken longer than
    /// a start ever does.
    Abandoned,
}

/// How the wait for a player stands. `None` is a player still starting, which is a wait
/// that goes on.
///
/// A window that is up arrives, the cap included: the video is on screen whether or not
/// the start took long, and ending a player that has one would take a picture away. What
/// is read before that is a player that is gone — what a process leaves behind is a
/// handle and not a window, so a window with no player behind it is not a preview — and
/// a start that has run past `VIDEO_START_WAIT_SECS` with no window to show for it is one
/// this app stops watching, because a spinner that never ends is worse than the desktop
/// it leaves behind.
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

/// How the wait for a *swap's* player stands: the same three answers, at a swap's own bound
/// instead of a hover's.
///
/// It is `player_wait`'s question asked of the one road that already has something on screen, and
/// what it is asked about is the one difference between the two: a hover is waiting for a window to
/// appear over an empty preview, and a swap is waiting for the picture the pin's host is drawing to
/// become the next film's, so that the box and the frame in it change together (see `PinSwapHold`).
/// A hover has nothing under its spinner that could arrive sooner, so ten seconds is a start nobody
/// has to watch; a swap is waiting with the file the pin is leaving still up, at the box the pin is
/// still at, and every tick of the wait is a tick of that old picture — so the bound is the one the
/// handover is given anywhere else (`VIDEO_START_WAIT_SECS`), which is where that road changes hands
/// anyway rather than leaving the picture to a player that is ending. The two being one number is the
/// point: a box that changed after its bound had run out would be a box of the next film's shape over
/// the previous film's frame, which is the frame this whole wait is for.
///
/// A player that is gone is the end of the wait whatever else is true, because what a dead process
/// leaves behind is a window nothing will draw into — and a picture that has changed hands has
/// arrived, bound or no bound, exactly as a window that is up has (see `player_wait`).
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

/// Stop video playback, on the thread the engine belongs to.
pub(super) fn stop_video_playback(media: &mut MediaData) {
    // A video the media engine is playing has no process and no window of its own: letting
    // the engine go is the whole of stopping it, and it is done here because this is where
    // every path that ends a video already comes through — the pointer leaving the file,
    // another preview taking its place, the `Videos` gate closing, a display change, a
    // resume from sleep, and the app itself.
    //
    // A sound is stopped here for the same reason and by the same call: the engine that plays
    // one is this app's own, and a sound FFmpeg plays instead is a process in `video_process`
    // below — the same field, killed the same way, because what ends either is the hover
    // ending.
    //
    // The engine's ending is this thread's to perform and no other's — a session belongs to
    // the thread that started it (see `video_player`'s `SESSION`) — so a take-down that runs
    // on some other thread kills the player process and leaves the media engine for the
    // thread that owns it (see `kill_player_process` and `hide_preview`).
    //
    // What a sound had played of its file is written down here rather than where it is heard:
    // a hover that is ending is a sound whose position is settled, and the memory the mode that
    // resumes one reads back is asked to keep what it has before the clock that measured it is
    // taken down (see `audio_seek::flush`).
    audio_seek::flush();

    if media.media_type.is_native_video() || media.media_type.is_audio() {
        video_player::stop();
    }

    kill_player_process(media);

    // With no pin up the hover's own host is the film no longer, whatever the media held: it goes
    // down on the preview thread that made it, so no black top-level window outlives the hover
    // (see `hover_film_host`). **Except the host a model was kept in**: that one goes off the screen
    // and stays, with its registration, for the next hover of the same file (see
    // `hover_film_host::keep_a_model_warm`, which answers by having taken the process).
    if !pinned() && !hover_film_host::a_model_is_kept_warm() {
        unsafe { hover_film_host::take_down_the_hover_film_host() };
    }
}

/// End the player process a preview holds, if it has one, and forget its window.
///
/// It is the half of a take-down that any thread may perform — a process is ended with a
/// handle, whatever thread holds it — which is what lets the hide on the Explorer hook's
/// thread end the `ffplay` a hover started without reaching for the media engine, whose
/// session is the preview thread's alone (see `stop_video_playback` and `hide_preview`).
pub(super) fn kill_player_process(media: &mut MediaData) {
    // **The one player this app does not kill is the resident**, and this is the whole of where that
    // rule lives: a hover's film is stopped on it — mpv goes idle with its window still up — so the
    // next hover loads its file on a player that is already there (see `mpv_resident`). Every other
    // pid, a pin's included, is killed below exactly as it always was.
    if let Some(pid) = media.video_process.as_ref().map(|process| process.id()) {
        if mpv_resident::finish(pid) {
            media.video_process = None;
            // Nothing was ended, so what a kill's own bookkeeping would have cleared is cleared
            // here: the player is no longer the film on screen, and the record of it as one goes
            // (see `clear_video_process_state`).
            ffplay_window::clear_video_process_state(pid);
            return;
        }
    }

    // **And a model's viewer is kept rather than ended**, for the same reason read the other way
    // round: a f3d has drawn a picture of a file nothing has moved, so the next hover of that file
    // is the same window shown again instead of a launch (see `hover_film_host::keep_a_model_warm`).
    // It is the model's own road — a film, a pin's player and everything else are killed below.
    if hover_film_host::keep_a_model_warm(&mut media.video_process, Some(media.media_type)) {
        VIDEO_HWND.store(0, Ordering::SeqCst);
        return;
    }

    let killed = media.video_process.as_ref().map(|process| process.id());
    if let Some(ref mut process) = media.video_process {
        // The pipe a player was told things on goes with the player: nothing is left behind for a
        // command to reach once the process is ended (see `mpv_ipc`). And so does any guard standing
        // behind it: a player that is gone is not a film to heal, and a `Silent` cure written down a
        // pipe with nobody at the other end is a rung spent on nothing (see `audio_guard`).
        mpv_ipc::forget_pipe(process.id());
        audio_guard::a_player_ended(process.id());
        // Kill only, never wait: a process stuck in kernel I/O would block the
        // caller (possibly the Explorer hook thread) indefinitely. The leftover
        // process checks confirm death and clear VIDEO_PID. **A resident a pin took
        // over is no longer the resident's to stop** (`finish` answered false), so it
        // is ended by its verified pid here instead of the no-op `Served` handle.
        #[cfg(not(test))]
        let was_taken_over = matches!(process, PlayerProcess::Served(_));
        #[cfg(test)]
        let was_taken_over = false;
        if was_taken_over {
            ffplay_window::terminate_player_pid(process.id());
        } else {
            let _ = process.kill();
        }
        // **And whether that kill was answered, where a trace asked** — a wait of nothing on the
        // handle this app still holds, which is a read rather than a wait and so is the one
        // observation this road can afford (see `PlayerProcess::exit_confirmed`). It is written down
        // because a player that outlives its kill goes on holding what it held, an audio endpoint
        // among it, and it is what the player begun a moment later has to get past.
        if playback_trace::wanted() {
            note_playback_trace!(
                "{}",
                playback_trace::a_kill(process.id(), process.exit_confirmed(), "player")
            );
        }
    }
    media.video_process = None;
    // **The hover's host goes with the player it was holding**, and only with that one: a pin's
    // teardown passes another player and must not take the hover's host with it (see
    // `hover_film_host`).
    if let Some(pid) = killed {
        unsafe { hover_film_host::take_down_the_hover_film_host_if_it_held(pid) };
    }
    // Clear the video window HWND. VIDEO_PID stays recorded until the process
    // is confirmed gone, so a surviving ffplay can still be found and killed.
    VIDEO_HWND.store(0, Ordering::SeqCst);
}

/// What is to be done with a player's window, in the one word both of the places that put one
/// somewhere read.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PlayerOrder {
    /// Put the window at its box in the topmost band, and put the pin back over it where one is
    /// up: the film is the picture, and the window that keeps the press on it is the pin's (see
    /// `place_player_window`).
    Raise,
    /// Leave the window exactly as it stands: a strip of the pin's chrome or its volume popup is
    /// drawn where the film is.
    Leave,
}

// The placement decision the last call to `player_order` on this thread came to.
//
// A test run has no screen to read a z-order off, and the answer a raiser acts on is the whole of
// what it can be asked here — so this is the record a test reads to know that every raiser asked
// the question at all (see `last_player_order`). It is the thread's own because the suite runs in
// parallel and a raiser on another test's thread must not answer for this one's. The release
// binary carries no part of it.
#[cfg(test)]
thread_local! {
    static LAST_PLAYER_ORDER: std::cell::Cell<Option<PlayerOrder>> =
        const { std::cell::Cell::new(None) };
}

/// The placement decision the last call to `player_order` on this thread came to (see
/// `LAST_PLAYER_ORDER`).
#[cfg(test)]
pub(super) fn last_player_order() -> Option<PlayerOrder> {
    LAST_PLAYER_ORDER.with(|order| order.get())
}

/// Write down the decision `player_order` came to, for this thread's test eye alone (see
/// `LAST_PLAYER_ORDER`).
#[cfg(test)]
fn note_player_order(order: PlayerOrder) {
    LAST_PLAYER_ORDER.with(|held| held.set(Some(order)));
}

// How many times a placement on this thread has put the pin back over the film it raised.
//
// The other half of the same invariant, and the half `LAST_PLAYER_ORDER` cannot carry: the answer
// is one fact and what a placement does with it is two — a window raised, and the pin put back
// over it — so a test that read only the answer could not tell a raise that leaves the pin under
// the film from one that does not. It is read and cleared together, so what a test asks is what
// the placement it caused did rather than what an earlier one did (see `take_pin_re_raises`).
#[cfg(test)]
thread_local! {
    static PIN_RE_RAISES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// How many times the pin has been put back over a raised film on this thread since this was last
/// asked (see `PIN_RE_RAISES`).
#[cfg(test)]
pub(super) fn take_pin_re_raises() -> usize {
    PIN_RE_RAISES.with(|held| held.replace(0))
}

/// Count one placement that put the pin back, for this thread's test eye alone (see
/// `PIN_RE_RAISES`).
#[cfg(test)]
fn note_pin_re_raise() {
    PIN_RE_RAISES.with(|held| held.set(held.get() + 1));
}

/// What is to be done with the player's window, from the facts both of the places that put one
/// somewhere can read.
///
/// **The answer is the raise for every film, mpv's included.** mpv's window is topmost like
/// FFmpeg's, and a film standing anywhere else is the fault this answer exists to not have:
/// Explorer is raised over whatever stands in the ordinary band the moment the user clicks into
/// it, while the band painted for the film goes on taking the press (see `film_band_is_hit_testable`).
/// Which film a pin draws is read off `video_process_image` — the same record the placement is
/// read off — rather than off the media, which is a fact about the file on screen and not about
/// whose window stands in its band.
///
/// The raise is held off for the same reasons it always was: a strip of the pin's chrome, the
/// volume popup or the card's menu is drawn where the film is.
///
/// **The hold-offs stand for mpv's film as they do for FFmpeg's.** A raise put over the pin
/// covers the caption and the transport bar the pin draws into the band over the media (see
/// `pin_overlay_chrome`), then the pin is put back over the film — a two-step reorder per tick,
/// per monitor pass and per drag move, which is the blink the chrome was seen doing. What keeps
/// the film visible under the chrome instead is mpv's own window holding its band from the first
/// frame it draws (see `--ontop` in `mpv_args`), and what keeps the press the pin's is the pin's
/// own raise, which the chrome block and the volume arm already do (see `event_loop`). What the
/// film still owes a band that has moved is the *place*, and that travels without a raise (see
/// `ensure_pinned_sibling_box`).
///
/// **And the card's menu is a hold-off of the same kind, for a window of its own** (see
/// `pin_menu_window`): the panel is drawn over the film, and every raise it gets is
/// `render_pin_menu`'s own (see `event_loop`, `open_pin_menu`). A raise of the film is therefore
/// the film over the panel for as long as the next tick takes — a panel that blinks wherever it
/// overlaps the picture, which is where a hand reads it (see `pin_menu_open`).
///
/// The media engine's route never reaches a placement at all: its band is painted into this app's
/// own window and it begins no player, so there is no window of somebody else's in the band for
/// either raiser to place and both find none (see
/// `only_an_mpv_players_window_is_placed_with_the_pins_chrome_up`).
pub(super) fn player_order(
    _image: &str,
    _pinned: bool,
    chrome_up: bool,
    volume_open: bool,
    menu_open: bool,
) -> PlayerOrder {
    // A strip of the pin's chrome, the volume popup and the card's menu are all refused for every
    // window there is: a raise puts the film over what this app is drawing — the caption and the
    // bar in the pin's strips over it, and the panel of a card's menu in a window of its own over
    // them. mpv's film holds its own band (`--ontop`) while the pin's own raise carries the press,
    // and a band that has moved is placed without a raise (see the note above and
    // `ensure_pinned_sibling_box`).
    let order = if chrome_up || volume_open || menu_open {
        PlayerOrder::Leave
    } else {
        PlayerOrder::Raise
    };

    #[cfg(test)]
    note_player_order(order);

    order
}

/// Put a player's window at `box_` in the topmost band, and put the pin back over it where one is
/// up.
///
/// **This is the one place either raiser puts a player's window somewhere**, so the two cannot
/// disagree about the band it goes in or about what has to be standing over it (see
/// `ensure_video_window_topmost`, `apply_noactivate_to_hwnd`).
///
/// **The raise is `HWND_TOPMOST`, and never a placement left to `SWP_NOZORDER`.** `SetWindowPos`
/// ignores its insert-after argument under that flag, so a window placed that way keeps whatever
/// order it happened to have — and any ordinary window the user activates, Explorer first among
/// them, is then raised over the film, while the band painted for it goes on taking the press (see
/// `film_band_is_hit_testable`).
///
/// **And the pin is put back over the film it just raised.** Both windows are topmost, so which of
/// the two stands in front is a question of which was raised last, and this app raises the player
/// on every tick and on every monitor pass — so the order is put in rather than left to whoever
/// raised last. What the pin's window owes above the film is the caption and the transport bar of
/// a video pin, which are drawn *into* the band over the media (see `pin_overlay_chrome`), and the
/// press on the picture, which has to be the pin's. This is this app's half of the belt-and-braces
/// with mpv's own `--ontop`: mpv holds its window up from the first frame it draws, and this is
/// what answers for the pin standing over it.
///
/// **A `Leave` never reaches here** — both raisers refuse it before asking (see `player_order`) —
/// so the pin is not re-raised, and the three hold-offs a `Leave` stands for are answered where
/// they are caused: a strip of the pin's chrome and an open volume popup each come
/// with a raise of the pin's own window (see `event_loop`'s chrome block, `toggle_pin_volume`), and
/// an open card's menu is a window of its own that the tick raises over the film every tick (see
/// `render_pin_menu`). Nor is a
/// hover's placement followed by one, because a hover has no pin to put over anything. What is
/// left is the pin being put back exactly where a pinned film was raised.
///
/// Where the window goes is the caller's own box and flags, so the monitor's
/// `SWP_NOMOVE`/`SWP_NOSIZE` and a tick's box are the same placement either way.
pub(super) unsafe fn place_player_window(
    hwnd: HWND,
    order: PlayerOrder,
    box_: ScreenRegion,
    flags: SET_WINDOW_POS_FLAGS,
) {
    // **A film the pin draws into its own host is not placed from the outside.** Its window is a
    // child of the pin's and the host's box is the band (see `ensure_pinned_sibling_box`), so there
    // is no place of the desktop's for this road to put it in and nothing for the pin to be raised
    // back over (see `pin_film_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        return;
    }

    let (x, y, width, height) = box_;
    let _ = SetWindowPos(hwnd, player_insert_after(), x, y, width, height, flags);

    // A raise with no pin standing is a hover's, and there is nothing to put over it — and a pin
    // that does not hold the front is raised over nothing at all: the film was just put *below* it,
    // which is the whole of the order that pair owes (see `player_insert_after`).
    let re_raise = order == PlayerOrder::Raise && pin_holds_the_front();

    #[cfg(test)]
    if re_raise {
        note_pin_re_raise();
    }

    if re_raise {
        raise_pinned_window(HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _));
    }
}

/// What a player's window is put under: the pin's own window while a pin is up and keeps the
/// ordinary band, and the topmost band where there is no pin to go under or the pin is Always On
/// Top.
///
/// **It is the pin's presence that asks this, never whether the pin holds the front.** A hover's
/// film holds the band because nothing of this app's stands over it, and so does the film of a pin
/// that is Always On Top, whose band is the setting's. What a pin in the ordinary band owes its
/// film is the place directly below itself — the front it holds or gave back is the pin's own and
/// moves no window of somebody else's.
///
/// **The pin's handle rather than a z-order command, because the pin is not to move.** With the
/// setting off the pin is an ordinary window, and one raised above all the others every time its
/// chrome came up — or every time a film was placed — is a window that is in front of whatever the
/// user is working in without ever having been asked to be, which is the setting saying the
/// opposite of what it did. What the chrome is owed is the *film's* place, and the film is the half
/// of the pair that may be given one: placed directly below the pin it is seen through the band and
/// drawn over by the caption and the bar, and the pair keeps exactly the place in the z-order the
/// user's own clicks gave it. That an insert-after handle that is not topmost also takes the window
/// *out* of the topmost band is the other half of it, and is what turns a film adopted from a
/// hover — whose window wore that band for the preview's sake — into an ordinary window again.
///
/// **A page the engine draws is not asked this**: it is put in front of the pin rather than behind
/// it, because a browser's surface blended through the band's hole is a resize that goes black (see
/// `Host::put_window`). What the two windows share is the band, not the side of the pin they stand
/// on.
pub(super) fn player_insert_after() -> HWND {
    // The band is the *hover's* to hold, and the setting's while the pin is Always On Top. What a
    // pin in the ordinary band keeps is the film under it, holding the front or having given it
    // back. Asked whether the pin holds the front instead, a demoted pin's film was put back in the
    // topmost band by the next placement — every tick — which is a picture floating over every
    // program with `Always On Top` off.
    if !pinned() || pin_always_on_top() {
        return HWND_TOPMOST;
    }

    let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    if pin.is_invalid() {
        // A pin that has no window of its own yet has nothing for the film to go under: it is
        // put in the ordinary band, which is where it was going to be anyway.
        HWND_NOTOPMOST
    } else {
        pin
    }
}

/// Put a pinned film directly below the pin's own window, so the caption and the transport bar
/// are drawn over the picture and neither window is raised above the program the user is working
/// in.
///
/// **This is the whole of what raising a pin that does not hold the front means** (see
/// `raise_pinned_window`): the pin has no fight to win and no business being raised, and the film
/// is the window that may be moved to give the chrome its place.
pub(super) unsafe fn put_player_under_the_pin() {
    let player = HWND(VIDEO_HWND.load(Ordering::SeqCst) as *mut _);
    if player.is_invalid() || !IsWindow(player).as_bool() {
        return;
    }

    let pin = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    if pin.is_invalid() || pin == player {
        return;
    }

    // Safety: the handle is a player this app started — or the window the engine draws into — and
    // the place it is put is a z-order position under this app's own window, with neither window
    // moved or sized. A window that has since gone is refused by the call rather than acted on.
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

/// Whether the player's window is already directly below the pin's, which is the answer that keeps
/// the tick from asking the Shell for an order it already has.
///
/// A pin with no player's window of its own — a picture, a page, the engine's own rows — has
/// nothing out of place to report: the answer is yes.
pub(super) unsafe fn player_is_under_the_pin(pin: HWND) -> bool {
    let player = HWND(VIDEO_HWND.load(Ordering::SeqCst) as *mut _);
    if player.is_invalid() {
        return true;
    }

    GetWindow(player, GW_HWNDPREV).is_ok_and(|above| above == pin)
}

/// Tell a pinned mpv film whether its own window is to hold the topmost band, which is the band
/// the pin holds rather than the player's own.
///
/// A film is launched `--ontop` because a hover is a window nothing may cover, and a film *adopted*
/// by a pin keeps what it was begun with — so a pin that does not hold the front would go on
/// standing over the program the user is working in, taking the clicks in the band they overlap,
/// while the pin belongs behind it. The same ask answers the band given back or owed again under a
/// film that is already running.
///
/// Nothing is asked where no mpv is the film on screen: FFmpeg's player is placed by this app and
/// has no opinion of its own to correct (see `mpv_ipc::set_ontop`).
pub(super) fn settle_pinned_mpv_ontop() {
    if !pinned() {
        return;
    }

    // **A film in the pin's own host has no band of the desktop's to be told about.** Its window is a
    // child of the pin's, so the pin is the order it stands in and the flag `--ontop` would hold is
    // not a window the user can see over anything (see `pin_film_host::the_pinned_player_was_begun_in_the_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        return;
    }

    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid == 0 || video_process_image_for(pid) != Some(MPV_IMAGE_NAME) {
        return;
    }

    let _ = mpv_ipc::set_ontop(pid, pin_holds_the_front());
}

/// What the last pass wrote about the film's window, and the answer it wrote: the raise road is asked
/// on every tick, and an answer that has not moved is the heartbeat a normal session's trace does not
/// need (938 of a 114 s run's lines were this family and `host visible`). A line is written where the
/// answer changes, so a run reads the transitions and the measurements rather than the polling.
static LAST_RAISED_FILM: Lazy<Mutex<(isize, &'static str)>> = Lazy::new(|| Mutex::new((0, "")));

/// Write what became of the film's window on this pass, where it is not what the last pass wrote.
fn trace_the_raised_film(window: isize, answer: &'static str) {
    trace_the_raised_film_with(window, answer, || answer.to_string());
}

/// Whether an answer is one the trace has not written yet: the same answer for the same window is the
/// polling line a normal session's trace does not need (see `trace_the_raised_film`).
fn the_raise_is_new(last: (isize, &str), window: isize, answer: &str) -> bool {
    last != (window, answer)
}

/// The same, with the line built only where the answer changed — the handle a shown window carries is
/// worth naming, and naming it on every tick is not.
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

/// Put the ffplay window where it belongs and on top of everything, re-discovering and re-asserting
/// its style by pid so that a window ffplay recreated is styled again rather than inherited.
///
/// **A player's window is raised here — and the pin is put back over it with it**, for every film
/// this app shows, mpv's included (see `place_player_window`, which is where both of those happen).
///
/// **This is the one place a player's window is raised, and the volume popup and the pin's
/// chrome are guarded here rather than by their callers.** That is the whole of the
/// arrangement: what either one floats over is the media, and the media of a video FFmpeg
/// plays *is* this window — a popup is drawn over the band, and a strip of the pin's chrome
/// stands over it in a window of its own, so a raise while either is up puts the film over the
/// thing the user is looking at. The tick was guarding the popup here, which covered the periodic
/// re-assertion and nothing else — a seek, a resize settling and the first appearance of a pinned
/// player all raise the window from their own call sites, and those are exactly the moments a popup
/// is most likely to be open, because all three of them are things a pinned window does while it is
/// being looked at. Guarding here rather than in four places is what makes it true rather than nearly
/// true.
///
/// **What a hold-off refuses is the raise, and never the band.** A player's window that is not on
/// screen is owed the band whatever is up over it — the band's rows are this app's own transparent
/// pixels, painted for that window to show through (see `film_band_is_hit_testable`), so one left
/// hidden is a hole with the desktop standing in it. A window that is not being drawn is not carried
/// over a strip the pin is showing by being put back (see `put_a_player_that_is_not_on_screen_back`).
pub(super) fn ensure_video_window_topmost(x: i32, y: i32, width: i32, height: i32) -> bool {
    // A collapsed pin has no band on screen, so nothing of the *pin's* is placed — not even the
    // hidden window a hold-off would otherwise put back: that place is a chrome-less film over
    // Explorer beside the bubble (see `hide_pinned_windows`).
    //
    // **And a collapsed pin places no window of anybody else's at all.** What a bubble shows of a
    // film is a picture it paints itself out of the frames read beside the player (see
    // `bubble_stream`), so there is nothing of the player's to carry into the circle and nothing to
    // put back where something has moved it.
    if pin_is_collapsed() {
        trace_the_raised_film(0, "topmost skipped: pin collapsed");
        return false;
    }
    // **A film drawn into the pin's host has no window of the desktop's to order, style or raise.**
    // The host is the picture and the pin is the order it stands in, so showing it is the
    // whole of what the band is owed — and the box this road was handed is a top-level player's,
    // not the host's. It is asked of the pairing rather than of the host alone: a pin that took up
    // a hover's top-level player has a host standing empty until a relaunch fills it, and that
    // player still has a window this road places (see `pin_film_host`).
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        // The band is owed its picture back, and the picture is the host — but only once the host has
        // a picture in it: a host shown empty is a black rectangle over the band, which is the film the
        // hover was playing, blanked (see `pin_film_host::create`).
        //
        // **"Has a picture" is the registration standing in the host and not the newest player**: for
        // the whole of a relaunch's wait the player before the replacement is frozen on screen and is
        // what the host is drawing, so asking the newest one declares a pin empty at a seek's instant
        // and takes the z-order re-assert off it for the wait (see `pin_film_host::the_host_is_drawing`).
        //
        // **Where the host stands is not this road's to say**, and the box it was handed is a
        // top-level player's rather than the band's: the band's box is the pin's, and it is given
        // by the roads that read it (see `ensure_pinned_sibling_box`).
        let host = pin_film_host::film_host().map_or(0, |host| host.0 as isize);
        if pin_film_host::the_host_is_drawing() {
            trace_the_raised_film(host, "topmost shown: pin host drawing");
            // SAFETY: the host is this app's own window — a child of the pin's or a window of the
            // desktop's — and `ShowWindow` takes any window and reports rather than faults.
            unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
        } else {
            trace_the_raised_film(host, "topmost skipped: pin host not drawing yet");
        }
        return true;
    }
    // **A hover's film in the app's own top-level host is not a window of the desktop's to order,
    // style or raise either.** The host is the picture and the box this road was handed is the
    // hover's own, so placing the host at it and showing it once the player's source is adopted is
    // the whole of what the hover is owed; neither the host nor the player's window is enumerated or
    // styled as a top-level window of its own (see `hover_film_host`).
    let hover_pid = VIDEO_PID.load(Ordering::SeqCst);
    // **A model kept warm is not on the screen, and nothing here is to put it back.** This road asks
    // whether a picture is owed its place in the band, and a warm one is a picture the user has
    // hovered away from: shown here it would be the hover coming back on a cadence of its own (see
    // `hover_film_host::keep_a_model_warm`).
    if hover_film_host::the_hover_player_was_begun_in_the_host(hover_pid)
        && !hover_film_host::the_warm_model_is(hover_pid)
    {
        unsafe { hover_film_host::place_the_hover_film_host((x, y, x + width, y + height)) };
        let host = hover_film_host::hover_film_host().map_or(0, |host| host.0 as isize);
        // **Shown on the picture rather than on the window**: a host is black until the Shell has
        // composed its registration, and this cadence lands on the same ticks a cold start does (see
        // `hover_film_host::the_hover_picture_is_ready`).
        if hover_film_host::the_hover_picture_is_ready(hover_pid) {
            trace_the_raised_film(host, "topmost shown: hover host drawing");
            unsafe { hover_film_host::set_the_hover_film_host_visible(true) };
        } else {
            trace_the_raised_film(host, "topmost skipped: hover host not drawing yet");
        }
        return true;
    }
    // What is to be done with the window, from the one answer both of the places that put one
    // somewhere read: everything held off — the pin's own chrome, its popup or its menu — is
    // nothing this road places, and a raise puts the pin back over the film it raised (see
    // `place_player_window`).
    //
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
        // The raise is what is held off and the band is still owed (see the note over this
        // function): a window that is not on screen goes back where it stands in the band, with no
        // raise for anything to be put back over.
        put_a_player_that_is_not_on_screen_back(x, y, width, height);
        return false;
    }

    // Re-discover/re-apply style by PID each time to survive ffplay window recreation
    // and keep topmost state resilient over time.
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

        // Re-assert desired style bits in case ffplay modified them, through the one list the
        // monitor asserts too (see `player_ex_style_for`).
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
            // **The player's window is the film's own and is shown by a process that may not hold the
            // foreground**, so what it landed over and who held the front are written with the show: a
            // spawn that took the front is read here rather than guessed at from the hole it left.
            format!(
                "topmost shown: player hwnd {hwnd:?} above={} foreground={}",
                pin_trace::what_is_above(hwnd),
                pin_trace::a_window_description(GetForegroundWindow())
            )
        });
    }

    true
}

/// What the tick does when the player's window is owed the front: raise the pin when its volume
/// popup is drawn into it, or put the player's window back over the band. It is one function so
/// that the pinned hosted film's reveal is the same road as every other one (see
/// `the_video_window_is_owed_the_front`).
pub(super) fn bring_the_video_window_to_the_front(video_pos: ScreenRegion) {
    if pin_volume_open() {
        unsafe { raise_pinned_window(HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _)) };
    } else {
        let _ = ensure_video_window_topmost(video_pos.0, video_pos.1, video_pos.2, video_pos.3);
    }
}

/// Put a player's window back in the band it is owed where it is not on screen, without the raise
/// the hold-off refuses and without touching the order either window stands in.
///
/// **The half of a hold-off that cannot mean a hole.** What a strip of the pin's chrome and an open
/// volume popup hold this road off from is the *raise*: a raise is what carries the film over the
/// strip the pin paints into the band (see `player_order`, `pin_overlay_chrome`). A window that is
/// not on screen is the other thing entirely, and the band is painted for it rather than over it —
/// this app's own transparent rows, which are the desktop when nothing of the player's is drawing in
/// them (see `film_band_is_hit_testable`).
///
/// **It is the road that puts a window that is not on screen back in the band**, without a raise:
/// a strip of the pin's chrome or an open popup holds the raise off and owes the band its window
/// all the same (see `player_order` and `ensure_pinned_sibling_box`).
///
/// The place is `SWP_NOZORDER`, which is what keeps the film under the pin that is standing over it:
/// the order is left exactly where it is, there is no raise here, and so there is nothing to put back
/// over anything (see `place_player_window`, and `ensure_pinned_sibling_box`, which carries a film
/// that travels with the band the same way for the same reason).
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

/// Whether the player's window is standing over the pin right now.
///
/// **The one thing about those two windows' order that this app cannot keep for itself.** Both are
/// topmost, so which of the two stands in front is which of them was raised last (see
/// `place_player_window`) — and the film is not raised by this app alone: mpv holds its own band
/// and stands itself back up on it (see `mpv_args`), which leaves the film over the pin, and with
/// it over the caption and the transport bar the pin draws into that band (see
/// `pin_overlay_chrome`). Everything this app holds off while a strip of that chrome is up (see
/// `player_order`) is what keeps *this app* from putting the film there; nothing keeps the player
/// from putting itself there.
///
/// The walk goes up from the pin and stops at the first window that is not topmost, which is where
/// the band both of them are in ends, so what it costs is the length of that band and not of the
/// desktop. A player's window that is not on screen covers nothing, and a band with no player's
/// window in it at all — a hover, or the media engine painting this app's own rows — is nobody
/// standing over anything.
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

        // What stands over the pin stands over it from inside the topmost band, and the band
        // ends at the first window that is not of it: a window above that one is not over the
        // pin, whatever it is.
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

    /// **The chain squares the pixels at the shape the film is displayed at, and never merely
    /// erases the ratio**: a file whose pixel is not square is drawn squashed by a `setsar=1` alone,
    /// because the renderer is handed a frame whose pixel aspect has been discarded rather than
    /// corrected. A `scale` *to* the displayed shape is what applies the ratio to the pixels, so it
    /// is in the chain of every film whose pixels are not square — and a film whose pixels already
    /// are keeps the argv it had before this change, no filter at all.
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

    /// **An answer the trace already wrote is not written again**: the raise road is asked on every
    /// tick, so the same answer for the same window is one line and every transition is one more.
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

    /// **A viewer this app began by hand is a player on the terms every other one is**: it is booked
    /// in under its own id, it is asked whether it has ended without waiting on it, its own report
    /// arrives on a pipe this app holds, and it is ended by a handle rather than by a note (see
    /// `PlayerProcess::NeverShown` and `never_shown`).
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

        // The pipe the viewer writes nothing into is at its end once the viewer has gone, and it is
        // handed over once — a second ask is a stream that does not exist.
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
