//! One mpv kept warm for hover films (the "resident"): begun with a hover player's argv and no
//! file, then handed each hover's file down its JSON IPC pipe (`mpv_ipc`).
//!
//! WHY: a film per hover costs a player per hover, and a player's first frame costs the spawn.
//! Measured here: `loadfile` on a running player puts its first frame up in 21–32 ms, a cold spawn
//! takes 200–400 ms. So the hover road keeps one mpv begun with a hover's own argv and no file, and
//! every hover after it is a file loaded down the pipe this app already talks to mpv on.
//!
//! GOTCHA: a resident is a process a good while before it is a pipe. mpv creates its end of the
//! JSON IPC 40–211 ms after spawn (measured here), so the first hover of a fresh resident has
//! nowhere to write its `loadfile` yet. That hover waits `PIPE_UP_WAIT` for the pipe; if the pipe is
//! not there in time the resident is left standing by rather than ended, so the next hover finds a
//! long-open pipe and is served down it (`serve`, `mpv_ipc::deliver_within`).
//!
//! Only the hover road: a pin's player is begun by `pin_playback` and `pin_install` as before, and
//! FFmpeg's player and the media engine are untouched.
//!
//! The resident's window is never on screen at its parked size and never takes the keyboard: begun
//! at `-32000,-32000,1x1` with `--force-window=yes`, off every display, with the launch's
//! `--focus-on*` switch where the build has one. It is noted as a hover about to show
//! (`ffplay_window::note_a_player_about_to_show`), but its birth calls neither
//! `note_player_process` nor `note_player_started`, so `video_process_image_for(pid)` is `None`
//! and the monitor's eager class search falls back to the latest image's class; the eager pass
//! adds `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` (`ffplay_window::eager_ex_style`). GOTCHA: the unlist
//! road for its `No file` window is `ffplay_window::note_a_window_to_unlist` (the launch comment
//! below covers it). A hover that shows it places it (over the preview) or thumbnails it (in the
//! hover host) at the hover's box, a resize mpv answers like any other; `serve` sizes the window to
//! the placement's box before handing the file over.
//!
//! What ends a hover does not end the resident: `video_playback::kill_player_process` asks
//! `finish(pid)`, which sends `stop` (mpv goes idle, window up) instead of killing; every other pid
//! (a pin's, FFmpeg's) is killed as before. What ends the resident is `MPV TTL` (`video_engine_idle`,
//! an `EngineIdle`): `Away` (default) when the run is away or the resident has stood by for
//! `afk_timer_seconds` (`app::afk::engine_is_idle`); `Seconds(n)` after n standby seconds (`0`,
//! `Never (0 seconds)`, at once); `Indefinite` never. A serving resident, or one a pin took over, is
//! never reaped.
//!
//! A pin that takes a hover's player takes the resident with it: the adopted player is the resident
//! (same process), so its record here is dropped at take-over (`a_pin_took_it_over`) and the next
//! hover film begins a fresh resident lazily once no pin stands (`serve`).

use super::pin_trace::note_pin_trace;
use super::*;
use crate::config::config::EngineIdle;

/// Window park position and side for the resident before a hover places it: off every display, at
/// the smallest window there is (see the module doc).
const PARKED_AT: (i32, i32) = (-32000, -32000);
const PARKED_SIZE: i32 = 1;

/// How long a resident just begun is waited on for its pipe (`mpv_ipc::load_file_within`).
///
/// GOTCHA: the process is not the pipe. Measured here with mpv 0.41.0: the pipe appears 40 ms after
/// spawn (warm cache) to 211 ms (first run), and a `loadfile` offered before that fails with
/// `ERROR_FILE_NOT_FOUND` at once (`mpv_ipc::deliver_within` retries until this deadline) — every
/// first hover of a fresh resident used to hit that. 120 ms catches a warm-cache start several times
/// over while staying well under the 200–400 ms cold launch a hover falls back to (`serve`).
pub(super) const PIPE_UP_WAIT: Duration = Duration::from_millis(120);

/// How long the resident is given to report a decoded frame (`video-params`) of the file handed to
/// it, and how often `await_the_file` polls.
///
/// The answer arrives in 21–32 ms when it comes at all; a player that has not answered inside 500 ms
/// is abandoned for this hover — the hover takes a cold player, and the resident is stopped and left
/// standing by for the next hover (`serve`).
const FILE_LOADED_WAIT: Duration = Duration::from_millis(500);
const FILE_LOADED_POLL: Duration = Duration::from_millis(2);

/// What a resident was begun with, as far as a later hover can disagree with it.
///
/// Every field is a command-line fact a running player cannot change: `program`, subtitles
/// (`--sid`/`--sub-auto`), decode (`--hwdec`), `behind_the_host` (`--ontop` is its negation), and
/// the mouse-binding file `input_conf`. A setting changed under a standing resident makes the next
/// hover end and re-begin it (`the_signature_still_stands`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) struct LaunchSignature {
    pub(super) program: PathBuf,
    pub(super) subtitles: bool,
    pub(super) hw_accel: bool,
    pub(super) behind_the_host: bool,
    pub(super) input_conf: Option<PathBuf>,
}

impl LaunchSignature {
    /// Snapshot of what the settings ask for now; `None` when no mpv program is installed
    /// (`video_hw::mpv_program`). `behind_the_host`: the picture is a host's thumbnail.
    fn of_the_machine(behind_the_host: bool) -> Option<Self> {
        let chosen = CONFIG
            .lock()
            .map(|config| config.mpv_path.clone())
            .unwrap_or_default();

        Some(Self {
            program: video_hw::mpv_program(&chosen, &codecs::mpv_installs())?,
            subtitles: subtitles_wanted(),
            hw_accel: video_hw_accel_wanted(),
            behind_the_host,
            input_conf: video_launch::mpv_input_conf().map(Path::to_path_buf),
        })
    }
}

/// The kept mpv: process, pipe name, launch signature, and whether it is serving a hover
/// (`serving`) or standing by since `idle_since` (its TTL clock).
struct Resident {
    player: PlayerProcess,
    pipe: String,
    signature: LaunchSignature,
    /// Whether a hover is showing on it; a serving resident is never reaped.
    serving: bool,
    /// When it last stopped serving (its TTL start), or `None` while serving.
    idle_since: Option<Instant>,
}

/// The one resident, or `None` while there is none.
static RESIDENT: Mutex<Option<Resident>> = Mutex::new(None);

/// Set once `shut_down_the_resident` begins: a late `serve` or `tick` must not begin a new mpv
/// behind a shutdown that already took the resident (`serve` rechecks it under `RESIDENT`'s lock).
static SHUTTING_DOWN: AtomicBool = AtomicBool::new(false);

fn shutting_down() -> bool {
    SHUTTING_DOWN.load(Ordering::Acquire)
}

/// Test-only: clear `SHUTTING_DOWN` after a test stood a shutdown up.
#[cfg(test)]
pub(super) fn reset_shutting_down_for_test() {
    SHUTTING_DOWN.store(false, Ordering::SeqCst);
}

/// Prototype A/B knob, not a setting: `RHP_NO_RESIDENT`.
///
/// Present (any value; presence is the whole switch, as for `RHP_PLAYBACK_TRACE`) = keep no resident:
/// every hover begins and ends its own player, the architecture before the resident. Used to A/B
/// while hunting a fault — a film playing with no sound and no Windows Volume Mixer session,
/// intermittent and not reproducible on `v0.4.5` (the tag the resident came after).
pub(super) const NO_RESIDENT_VARIABLE: &str = "RHP_NO_RESIDENT";

/// Whether the hover road keeps a resident: in a release build unless `RHP_NO_RESIDENT` is present
/// (`keeping_a_resident_from`); in a test build only on a thread that asked for it
/// (`keep_a_resident_in_a_test`). The test seam is per-thread and off by default so other hover
/// tests keep the launch they were written for (a shared resident would stand one noted player in
/// for two launches); the release binary carries no part of it.
#[cfg(not(test))]
fn keeping_a_resident() -> bool {
    keeping_a_resident_from(std::env::var_os(NO_RESIDENT_VARIABLE).as_deref())
}

/// Knob answer for one environment value: resident kept iff the variable is absent (`None`).
pub(super) fn keeping_a_resident_from(value: Option<&std::ffi::OsStr>) -> bool {
    value.is_none()
}

#[cfg(test)]
fn keeping_a_resident() -> bool {
    // The thread's own answer, not the process's: a resident test must not change the launch any
    // other test's hover gets while it runs beside it.
    RESIDENT_ASKED.with(|held| held.get())
}

#[cfg(test)]
thread_local! {
    static RESIDENT_ASKED: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// Turn the resident seam on or off for this test thread; turning it off also ends any resident this
/// thread had begun (`keeping_a_resident`).
#[cfg(test)]
pub(super) fn keep_a_resident_in_a_test(keep: bool) {
    RESIDENT_ASKED.with(|held| held.set(keep));
    if let Ok(mut slot) = RESIDENT.lock() {
        if let Some(resident) = slot.take() {
            end(resident);
        }
    }
}

/// The resident serving a hover: the `PlayerProcess` handle the launch hands on, the same type every
/// other road's player is.
pub(super) struct Served {
    pub(super) player: PlayerProcess,
}

/// Whether a hover may be loaded on the resident: only with no pin standing (`a_pin_stands` false); a
/// pin's film is a picture of its own and a hover under it keeps the launch it has today.
pub(super) fn the_resident_may_serve(a_pin_stands: bool) -> bool {
    !a_pin_stands
}

/// Whether a standby resident may be reaped: not `serving`, not `pin_owned`, and the shared
/// [`crate::app::afk::engine_is_idle`] rule has expired for `idle_for`. Serving or pin-owned
/// residents are never this app's to end, however long the clock ran; `Away` caps standby time at
/// the away timer as well as following the run's away clock.
pub(super) fn the_resident_may_be_reaped(
    serving: bool,
    pin_owned: bool,
    idle: EngineIdle,
    idle_for: Duration,
) -> bool {
    !serving && !pin_owned && crate::app::afk::engine_is_idle(idle, idle_for)
}

/// Wait for the `loadfile` line: `Some(PIPE_UP_WAIT)` when this hover began the resident, `None` for
/// one already standing.
///
/// WHY: a standing resident's pipe is long open, so `mpv_ipc::load_file` writes at once; waiting
/// would pay `mpv_ipc::deliver_within`'s pipe wait for nothing. A rule of its own so it is testable:
/// both roads send the same line bytes (`mpv_ipc::load_file_line`), and a test build notes the line
/// rather than writing it, so the suite cannot tell the two calls apart from output alone.
pub(super) fn the_wait_for_the_pipe(begun_now: bool) -> Option<Duration> {
    begun_now.then_some(PIPE_UP_WAIT)
}

/// Trace word for why a reaped resident was let go: `"away"` (`EngineIdle::Away`) or `"ttl"` (any
/// `Seconds`; `Indefinite` never reaches reaping).
fn the_ttl_word(idle: EngineIdle) -> &'static str {
    match idle {
        EngineIdle::Away => "away",
        EngineIdle::Seconds(_) | EngineIdle::Indefinite => "ttl",
    }
}

/// `MPV TTL` from `CONFIG` (`video_engine_idle`); `EngineIdle::Away` if the config lock is poisoned.
fn the_ttl() -> EngineIdle {
    CONFIG
        .lock()
        .map(|config| config.video_engine_idle)
        .unwrap_or(EngineIdle::Away)
}

/// Whether a resident begun with `begun` still matches what the settings ask for (`wanted`).
pub(super) fn the_signature_still_stands(
    begun: &LaunchSignature,
    wanted: &LaunchSignature,
) -> bool {
    begun == wanted
}

/// Whether the player process has exited (`try_wait`, non-blocking).
fn the_player_has_ended(player: &mut PlayerProcess) -> bool {
    matches!(player.try_wait(), Ok(Some(_)))
}

/// Pid of the resident, or `None` while there is none.
pub(super) fn the_resident_pid() -> Option<u32> {
    RESIDENT
        .lock()
        .ok()
        .and_then(|slot| slot.as_ref().map(|resident| resident.player.id()))
}

/// Whether `pid` is the resident: `ffplay_window::kill_stray_video_process` skips it (a resident is
/// never a stray).
pub(super) fn holds_the_pid(pid: u32) -> bool {
    the_resident_pid() == Some(pid)
}

/// Spawn a resident from `signature` and return it without storing it; the caller writes `RESIDENT`
/// under its lock (`serve`, `begin_a_resident_for_a_test`).
fn begun(signature: LaunchSignature, volume: u32, audio_off: bool) -> Option<Resident> {
    let ipc = mpv_ipc::next_pipe_name();

    // The hover's own argv with no file: `mpv_args` writes its `path` as the first argument, so it
    // is built with an empty path and `args.remove(0)` drops it. Every flag a hover player would get
    // is the resident's, which is what makes a file loaded on it the same player.
    let mut args = video_launch::mpv_args(
        Path::new(""),
        PARKED_AT.0,
        PARKED_AT.1,
        PARKED_SIZE,
        PARKED_SIZE,
        0.0,
        false,
        volume,
        None,
        signature.hw_accel,
        signature.subtitles,
        signature.input_conf.as_deref(),
        &ipc,
        // Bitblt swapchain (`flip = false`): a thumbnail source is layered invisible and a layered
        // window cannot have a flip-model swapchain (`video_launch::the_thumbnail_swapchain_flip`);
        // the `RHP_THUMBNAIL_FLIP` knob is a per-launch experiment for cold players only.
        false,
        !signature.behind_the_host,
        // Launched like any other player: `playback_trace::asked()` adds the two log flags only
        // when a trace is on.
        playback_trace::asked(),
    );
    args.remove(0);
    // The two flags that make it a resident: no file to play (`--idle=yes`) and a window to draw
    // into while there is none (`--force-window=yes`).
    args.push("--idle=yes".to_string());
    args.push("--force-window=yes".to_string());
    if let Some(switch) = video_launch::hover_focus_switch(video_launch::the_focus_on_support()) {
        args.push(switch.to_string());
    }

    let mut command = engine_processes::hidden_command(&signature.program);
    command
        .args(args)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null());

    let player = spawn_player(&mut command)?;
    let pid = player.id();

    // Style the window before mpv shows it: the eager pass adds `WS_EX_NOACTIVATE`, the discipline
    // every hover player's window is begun under (`ffplay_window::note_a_player_about_to_show`).
    //
    // GOTCHA: `--force-window=yes` makes a real top-level window with no file in it, which mpv may
    // show before the eager pass sees it. `note_a_window_to_unlist` names the pid for the road that
    // strips the window from the Shell's lists even after a show (`ffplay_window::note_a_window_to_unlist`,
    // `eager_ex_style`); the gap costs a taskbar button titled `No file` at worst.
    ffplay_window::note_a_player_about_to_show(pid, true);
    ffplay_window::note_a_window_to_unlist(pid);
    mpv_ipc::remember_pipe(pid, &ipc, audio_off);
    // Book it as this app's player so a run that never ends it is answered for by the next
    // (`engine_processes::record_player`); a hover served by it re-records the same pid without a
    // second write (`video_playback::note_player_started`, `engine_processes::record_as`).
    engine_processes::record_player(MPV_IMAGE_NAME, pid);
    note_pin_trace!("mpv resident begun pid {pid}");

    Some(Resident {
        player,
        pipe: ipc,
        signature,
        serving: false,
        // A non-serving resident starts its TTL at birth, so a resident created idle is one `tick`
        // can always reap rather than one whose clock never ran.
        idle_since: Some(Instant::now()),
    })
}

/// End a resident: forget its pipe record, kill the process, forget it in `engine_processes`.
fn end(resident: Resident) {
    let pid = resident.player.id();
    let mut player = resident.player;
    mpv_ipc::forget_pipe(pid);
    let _ = player.kill();
    engine_processes::forget(pid);
}

/// Stand up a resident for a test with nothing loaded on it: a test answers `mpv_ipc::answer_a_read`
/// for this pid before the hover served by it (`serve`).
#[cfg(test)]
pub(super) fn begin_a_resident_for_a_test(behind_the_host: bool) -> Option<u32> {
    let signature = LaunchSignature::of_the_machine(behind_the_host)?;
    let volume = current_video_volume();
    let mut slot = RESIDENT.lock().ok()?;
    *slot = begun(
        signature,
        volume,
        video_launch::mpv_launched_without_audio(volume),
    );
    slot.as_ref().map(|resident| resident.player.id())
}

/// Serve `path` from the resident: reuse the standing one (ending it first if exited or its
/// signature changed) or begin one, load `path`, set `volume`, unpause, and wait for a decoded frame.
///
/// Returns `None` — leaving the caller to begin a cold player — on shutdown, `RHP_NO_RESIDENT`, a pin
/// standing, no usable mpv program, or a failed offer/volume/pause/frame wait. CONTRACT: none of
/// those ends the resident: a resident whose pipe was not up or that never drew is stopped
/// (`mpv_ipc::stop_playing`) and left standby with `serving = false` and its TTL restarted, so the
/// next hover can be served by it.
pub(super) fn serve(
    path: &Path,
    volume: u32,
    behind_the_host: bool,
    box_: (i32, i32, i32, i32),
) -> Option<Served> {
    if shutting_down() || !keeping_a_resident() || !the_resident_may_serve(pinned()) {
        return None;
    }

    let signature = LaunchSignature::of_the_machine(behind_the_host)?;
    let audio_off = video_launch::mpv_launched_without_audio(volume);
    // Whether this hover is the one that began the resident: the only case its pipe may not be there
    // yet (`PIPE_UP_WAIT`).
    let begun_now;
    let (pid, pipe) = {
        let mut slot = RESIDENT.lock().ok()?;

        // Recheck under the lock: a shutdown that latched while this call waited for the lock already
        // took the resident, and nothing is begun after it.
        if shutting_down() {
            return None;
        }

        // An ended resident is no resident: drop the record and pipe rather than serving a pid that is
        // gone.
        if slot
            .as_mut()
            .is_some_and(|resident| the_player_has_ended(&mut resident.player))
        {
            if let Some(resident) = slot.take() {
                let ended = resident.player.id();
                mpv_ipc::forget_pipe(ended);
                engine_processes::forget(ended);
                note_pin_trace!("mpv resident let go (exit)");
            }
        }
        // A command-line setting changed: end the standing resident and begin one for the new
        // signature (`LaunchSignature`).
        if let Some(resident) = slot.as_ref() {
            if !the_signature_still_stands(&resident.signature, &signature) {
                if let Some(resident) = slot.take() {
                    end(resident);
                    note_pin_trace!("mpv resident let go (mismatch)");
                }
            }
        }
        begun_now = slot.is_none();
        if begun_now {
            *slot = begun(signature, volume, audio_off);
        }

        let resident = slot.as_mut()?;
        resident.serving = true;
        resident.idle_since = None;
        (resident.player.id(), resident.pipe.clone())
    };

    // Re-name the pipe before the file and re-ask the level per file: the command line's per-file
    // options (including `--aid=no`) apply to every file a player loads (`mpv_ipc::set_volume`).
    // The record holds one pipe at a time, so a resident that stood by while a cold player was begun
    // for the previous hover is gone from `CURRENT_PIPE`; naming it here is what keeps a warming
    // resident reachable (`mpv_ipc::remember_pipe`).
    let started = Instant::now();
    mpv_ipc::remember_pipe(pid, &pipe, audio_off);

    // Size the resident's window to the box its one placement will ask for before handing the file
    // over: it stands at a 1x1 window (`PARKED_AT`), and a source grown to a 4K size after its first
    // frame holds the 1x1 picture while the crop follows the grown window — black around a pixel-wide
    // picture for seconds (`pin_film_thumbnail::the_box_a_source_is_born_at`). Sized first, the player
    // configures its output for the placement's box, like a cold player's `--geometry`.
    //
    // `behind_the_host` selects the probe's measured film size (clamped by the one placement); a film
    // drawn over the preview or nothing measured gets the hover's own box. A player that has not made
    // its window yet is not waited for: `ffplay_window::size_a_players_window` finds none and returns;
    // the window arrives after the pipe (`PIPE_UP_WAIT`) and the placement asks the same box.
    let (born_width, born_height) =
        pin_film_thumbnail::the_box_a_source_is_born_at(path, behind_the_host, box_);
    if (born_width, born_height) != (PARKED_SIZE, PARKED_SIZE) {
        unsafe { ffplay_window::size_a_players_window(pid, (born_width, born_height)) };
    }

    let offered = match the_wait_for_the_pipe(begun_now) {
        Some(within) => mpv_ipc::load_file_within(pid, path, within),
        None => mpv_ipc::load_file(pid, path),
    };
    // The guard learns this level from `audio_guard::arm` on the caller's return, not from a second
    // write here (`audio_guard::the_level_moved`): a call of its own would write one fact twice.
    let asked = offered && mpv_ipc::set_volume(pid, volume);

    // Play from the beginning, not held where the last file was left: `loadfile ... replace` plus
    // `pause=false` is what a hover's film is.
    let asked = asked && mpv_ipc::set_paused(pid, false);

    if asked && await_the_file(pid) {
        note_pin_trace!(
            "hover loadfile {} first frame in {} ms",
            pin_trace::path_name(path),
            started.elapsed().as_millis()
        );
        return Some(Served {
            player: PlayerProcess::for_the_resident(pid),
        });
    }

    note_pin_trace!(
        "hover loadfile failed ({}), began a cold player",
        if asked { "no frame" } else { "the pipe" }
    );
    note_pin_trace!(
        "hover resident left warming ({})",
        if asked { "no frame" } else { "the pipe" }
    );

    // Stand by rather than end: a pipe not open yet or a frame not landed inside `FILE_LOADED_WAIT`
    // is still usable by the next hover. Stop the film and restart the TTL clock so `tick` can reap
    // it when it is truly of no use, and so it holds no hover while waiting.
    if let Ok(mut slot) = RESIDENT.lock() {
        if let Some(resident) = slot.as_mut().filter(|resident| resident.player.id() == pid) {
            let _ = mpv_ipc::stop_playing(pid);
            resident.serving = false;
            resident.idle_since = Some(Instant::now());
        }
    }

    None
}

/// Wait for the player's own word that the file it was handed has a decoded frame, bounded by
/// `FILE_LOADED_WAIT`.
///
/// CONTRACT: `true` only when `video-params` is reported (a decoded frame of the file) inside
/// `FILE_LOADED_WAIT`; the caller blocks at most `FILE_LOADED_WAIT + 100 ms`. The polling loop runs
/// on a spawned thread; each `mpv_ipc::get_property` is bounded at `READ_WAIT` (10 ms) and repeated
/// every `FILE_LOADED_POLL` (2 ms). `video-params` is what mpv reports once it has decoded a frame —
/// the picture a served hover needs.
fn await_the_file(pid: u32) -> bool {
    let (said, heard) = channel();
    std::thread::spawn(move || {
        let deadline = Instant::now() + FILE_LOADED_WAIT;
        loop {
            if mpv_ipc::get_property(pid, "video-params").is_some() {
                break said.send(true).is_ok();
            }
            if Instant::now() >= deadline {
                break said.send(false).is_ok();
            }
            std::thread::sleep(FILE_LOADED_POLL);
        }
    });

    heard
        .recv_timeout(FILE_LOADED_WAIT + Duration::from_millis(100))
        .unwrap_or(false)
}

/// The hover served by `pid` ended: stop the film on the resident (`mpv_ipc::stop_playing`), end the
/// audio guard's episode, mark it standby and start its TTL — the resident is not ended.
///
/// CONTRACT: `true` iff `pid` is the resident — the one question
/// `video_playback::kill_player_process` asks; `false` means every other player is killed as before.
pub(super) fn finish(pid: u32) -> bool {
    let Ok(mut slot) = RESIDENT.lock() else {
        return false;
    };
    let Some(resident) = slot.as_mut().filter(|resident| resident.player.id() == pid) else {
        return false;
    };

    let _ = mpv_ipc::stop_playing(pid);
    // The guard's episode is over even though the player stands by: a probe waking after it would
    // write an audio property on an idle player; the next serve arms a fresh ladder
    // (`audio_guard::arm`).
    audio_guard::a_player_ended(pid);
    resident.serving = false;
    resident.idle_since = Some(Instant::now());
    true
}

/// A pin took the hover's player over as its own picture
/// (`pin_film_host::promote_the_hover_film_host`): drop the resident record iff it is `VIDEO_PID`.
///
/// The process is untouched (the pin draws it): nothing loads a hover file on it, reaps it or ends
/// it but the pin. The next hover film begins a fresh resident lazily once no pin stands (`serve`).
pub(super) fn a_pin_took_it_over() {
    let Ok(mut slot) = RESIDENT.lock() else {
        return;
    };
    let took_it = slot
        .as_ref()
        .is_some_and(|resident| resident.player.id() == VIDEO_PID.load(Ordering::SeqCst));
    if !took_it {
        return;
    }
    if let Some(resident) = slot.take() {
        note_pin_trace!(
            "mpv resident let go (a pin took it over) pid {}",
            resident.player.id()
        );
    }
}

/// One pass of the preview tick on the resident: drop a record whose process exited; end a standby
/// resident whose `MPV TTL` ran out (`the_resident_may_be_reaped`).
///
/// Never begins a resident: one is begun only where a hover is served (`serve`), so no idle player is
/// held for nothing after a pin closes or in a mode that serves no hover film.
pub(super) fn tick() {
    if shutting_down() || !keeping_a_resident() {
        return;
    }
    let Ok(mut slot) = RESIDENT.lock() else {
        return;
    };

    // An ended resident (a pin's relaunch ended it, or it came apart) is no resident: drop the record
    // so the next hover begins one lazily (`serve`).
    if slot
        .as_mut()
        .is_some_and(|resident| the_player_has_ended(&mut resident.player))
    {
        if let Some(resident) = slot.take() {
            let ended = resident.player.id();
            mpv_ipc::forget_pipe(ended);
            engine_processes::forget(ended);
            note_pin_trace!("mpv resident let go (exit)");
        }
    }

    let idle = the_ttl();
    let expired = slot.as_ref().is_some_and(|resident| {
        !resident.serving
            && resident.idle_since.is_some_and(|since| {
                the_resident_may_be_reaped(false, false, idle, since.elapsed())
            })
    });
    if expired {
        if let Some(resident) = slot.take() {
            end(resident);
            note_pin_trace!("mpv resident let go ({})", the_ttl_word(idle));
        }
    }
}

/// End the resident because the app is ending; sets `SHUTTING_DOWN` first so no late `serve` or
/// `tick` begins a new mpv.
pub(crate) fn shut_down_the_resident() {
    // ORDER: latch before taking the lock; `serve` and `tick` recheck the latch under it.
    SHUTTING_DOWN.store(true, Ordering::SeqCst);
    let Ok(mut slot) = RESIDENT.lock() else {
        return;
    };
    if let Some(resident) = slot.take() {
        end(resident);
        note_pin_trace!("mpv resident let go (the app is ending)");
    }
}
