//! Bubble frames for a film an external player (`ffplay`/`mpv`) draws: one second decode of the file
//! read beside that player, capped at the bubble's frame rate.
//!
//! GOTCHA: the external player draws in its own window and cannot stream frames: `ffplay` has no
//! interface, and `mpv`'s IPC answers properties (`mpv_ipc::get_property`) or writes a one-off
//! screenshot file (`mpv_ipc::screenshot_to_file`, used for the collapse still by
//! `src/ui/preview_window/pin_bubble.rs::screenshot_of_the_film`), not live frames. A moving bubble
//! is therefore a second read of the file: one decode begun at the player's playhead, keeping only
//! the newest frame, cover-scaled/cropped to the bubble square, at `BUBBLE_STREAM_FPS`.
//!
//! WHY one road for both players: a bubble paints the picture itself; moving a player window into
//! the circle means fighting its own region, topmost band and resizes
//! (`src/ui/preview_window/pin_bubble.rs::bubble_art`). The start second comes from this app's
//! transport clock, not a question to the player, so the bubble follows the clock the pin bar is
//! drawn from; mpv's launch lag (a few hundred ms) shifts the bubble by that much. Asking mpv for
//! `time-pos` is not done here: the bar and the bubble read `pin_playback::pin_playhead`.
//!
//! Pacing: `ffplay` is given `-re` and reads at the recorded rate; mpv's encode mode (`--vo=lavc`
//! with `--o=-`) writes as fast as it decodes, so `read_frames` sleeps out each frame interval
//! itself (`stream_command` returns `paced`). Without that wait a few-minute film decodes in a
//! fraction of a second and the bubble skips through it.
//!
//! Stream identity (`StreamKey`): film path + player run (`started` instant) + square side. A seek
//! on the FFmpeg route relaunches the player at a new second (`RestartReason::Seek`); a volume
//! change relaunches nothing (`RestartReason::Volume` has no production producer) — an ffplay level
//! settles on its mixer session (`pin_chrome_layout.rs::settle_pin_volume` ->
//! `ffplay_window.rs::ask_the_ffplay_its_level`), an mpv level over its pipe, the engine live. An
//! mpv seek rebases the transport onto the seek second (`pin_playback::seek_pinned_playback`,
//! `pin_playback::restart_pinned_player`). Either way a new key means a new stream. A stream whose
//! child has gone is refused for that key instead of respawned every tick; a player begun afresh is
//! a new key and streams again.
//!
//! Nothing here is a frame the bubble must have: the collapse still (`pin_bubble::grab_bubble_frame`)
//! stands until a frame lands and again wherever there is no frame to hold — stream cannot start, film
//! gone, decoder refuses the command (`pin_bubble::bubble_art`). A paused film is the one thing that
//! puts its own frame in that place: the frame it stopped on (`Stream::Held`), also stored in the
//! still slot so letting go again does not flash the collapse second (`pin_bubble::keep_bubble_frame`).

use super::*;
use std::process::ChildStdout;

/// Stream decode frame-rate cap (25 fps): a bubble is `PIN_BUBBLE_PIXELS` (44) logical px across,
/// scaled by display DPI in `pin_bubble::bubble_side`, so a film's own rate is wasted frames; pipe
/// reads, locks and paints are paid per frame.
const BUBBLE_STREAM_FPS: u32 = 25;

/// Identity of a stream: film path, the player run (`started`, the transport's launch instant), and
/// the square side in physical px (`bubble_side`).
///
/// The playhead second (`Wanted::at`) is not part of the key: it is only where a new stream starts;
/// a running stream has moved past it.
#[derive(Clone, PartialEq, Eq)]
struct StreamKey {
    path: PathBuf,
    started: Instant,
    side: u32,
}

/// A stream wanted this tick: its key and the playhead second to seek the decode to.
/// UNIT: `at` in seconds, matching `PinTransport::started`'s second.
struct Wanted {
    key: StreamKey,
    at: f64,
}

/// A live stream: the decode child, its key, and the newest landed frame.
struct Running {
    /// Decode process; `None` for a test stand-in stream (tests start no process; see
    /// `stand_a_running_stream`).
    child: Option<Child>,
    key: StreamKey,
    /// Newest frame (BGRA, `side * side * 4` bytes), written by the reader thread and read by the
    /// bubble paint.
    ///
    /// Single slot, not a queue: a bubble only ever shows the newest frame, so a decoder ahead of the
    /// paint merely drops frames (`read_frames`).
    latest: Arc<Mutex<Option<Vec<u8>>>>,
}

/// State of `STREAM`: running, held on a stopped film's frame, or refused for a key.
enum Stream {
    /// Frames are arriving.
    Running(Running),
    /// Film is stopped (paused or at its end) with the newest frame it showed, so a paused bubble
    /// shows the second it stopped at rather than the older collapse still (`settle`, `latest_frame`).
    Held {
        key: StreamKey,
        latest: Option<Vec<u8>>,
    },
    /// Failed/refused key; remembered so that key is asked once, not once per tick.
    Refused(StreamKey),
}

static STREAM: Lazy<Mutex<Option<Stream>>> = Lazy::new(|| Mutex::new(None));

/// Newest frame and its square side for the bubble paint, or `None` to fall back to the collapse
/// still (`pin_bubble::BUBBLE_FRAME`).
///
/// INVARIANT: a `Running` stream whose child has gone must not answer its last frame (a bubble would
/// look like a finished film is still playing): `settle` ends it via `end`/`refuse`, clearing the
/// slot; a paused film answers the frame it stopped on via `Stream::Held`.
pub(super) fn latest_frame() -> Option<(Vec<u8>, u32)> {
    // Test stand-in frame for paint-only tests (see `stand_live_frame`).
    #[cfg(test)]
    if let Some(stood_in) = stood_in_frame() {
        return Some(stood_in);
    }

    let stream = STREAM.lock().ok()?;
    match stream.as_ref()? {
        Stream::Running(running) => {
            let frame = running.latest.lock().ok()?.clone()?;
            Some((frame, running.key.side))
        }
        Stream::Held { key, latest } => latest.clone().map(|frame| (frame, key.side)),
        Stream::Refused(_) => None,
    }
}

/// Reconcile `STREAM` with the world each tick: whether the pin is a bubble whose film is playing,
/// the bubble's on-screen box, and the playhead.
///
/// WHY: the answer is derived from world state, not from hooks — a level change, seek, loop, film
/// swap behind the bubble, or move between displays all surface as a different `wanted_stream` and
/// need no dedicated invalidation. Called from the bubble repaint in
/// `src/ui/preview_window/event_loop.rs::run_preview_window`.
pub(super) fn settle(playing: bool, box_: Option<ScreenRegion>) {
    let wanted = box_.filter(|_| playing).and_then(wanted_stream);

    // A stopped film keeps its own frame: `!playing` with the bubble on screen (user paused, or the
    // player stopped at the film's end) is where the picture is; showing the collapse still would be
    // half an hour behind for a long film (`Stream::Held`). The catch-all arm keeps the frame only if
    // `keep_a_stopped_films_frame && alive(child) && the_film_the_pin_shows_is(path)` and a frame
    // landed in the slot.
    let keep_a_stopped_films_frame = !playing && box_.is_some();

    let Ok(mut stream) = STREAM.lock() else {
        return;
    };
    let held = stream.take();
    drop(stream);

    // Existing state is answered first with no window call, process or pipe: a stream matching the
    // wanted key whose child is alive stays as is; a refusal for the same key also stays. A command
    // the build refused is not worth a process every tick (see module doc).
    match (held, &wanted) {
        (Some(Stream::Running(mut running)), Some(wanted)) if running.key == wanted.key => {
            if alive(&mut running) {
                return hold(Stream::Running(running));
            }
            // Child for this key has gone: nothing is running, and this film at this point of this
            // player run is refused rather than restarted (see module doc). `end` clears the landed
            // frame so the bubble paints its still.
            let key = running.key.clone();
            end(running);
            return refuse(key);
        }
        (Some(Stream::Held { key, .. }), Some(wanted)) if key == wanted.key => {
            // Film resumed at the same point of the same player run: the held frame is dropped (a
            // stopped picture is not a moving one) and a new read starts below.
        }
        (Some(Stream::Held { key, latest }), _)
            if keep_a_stopped_films_frame && the_film_the_pin_shows_is(&key.path) =>
        {
            // Still stopped: keep the held frame on every pause tick, not only the first, or the
            // bubble falls back to the collapse still the next tick (`Stream::Held`).
            return hold(Stream::Held { key, latest });
        }
        (Some(Stream::Refused(key)), Some(wanted)) if key == wanted.key => {
            return hold(Stream::Refused(key));
        }
        (held, _) => {
            // Everything else is over; a live child is ended. Its newest frame is kept only where
            // `stopped` holds (film stopped, child alive, film still the pin's; see
            // `keep_a_stopped_films_frame`); otherwise it is dropped.
            if let Some(Stream::Running(mut running)) = held {
                let stopped = keep_a_stopped_films_frame
                    && alive(&mut running)
                    && the_film_the_pin_shows_is(&running.key.path);
                let stopped_on = stopped
                    .then(|| running.latest.lock().ok().and_then(|mut slot| slot.take()))
                    .flatten();
                let key = running.key.clone();
                end(running);

                if let Some(frame) = stopped_on {
                    // Store it in the collapse-still slot too: a resumed read's first frame is a
                    // moment away, and until it lands the bubble must show the paused second, not the
                    // collapse second (`pin_bubble::keep_bubble_frame`).
                    keep_bubble_frame(&frame, key.side);
                    return hold(Stream::Held {
                        key,
                        latest: Some(frame),
                    });
                }
            }
        }
    }

    let Some(wanted) = wanted else {
        return;
    };

    hold(start(wanted));
}

/// The stream the bubble should have, if any: a film an external player is drawing, at the player's
/// playhead second, in the square the bubble stands in.
///
/// Only `MediaType::Video` (external player) is streamed. `MediaType::NativeVideo` frames are already
/// held by app media (`pin_bubble::bubble_art` -> `bubble_thumbnail`), and an external player's film
/// has no frame here at all; mpv can be asked for a position or a screenshot file, not a frame
/// stream. No OS probe or process here, so this is safe to call every tick.
///
/// UNIT: `at` is the playhead in seconds (`pinned_playhead`), not the player's launch second: a film
/// pinned half an hour ago starts its decode where the film is now.
///
/// CONTRACT: playhead = this app's transport clock over the player's start (`pin_playback::pin_playhead`
/// -> `transport_clock` for `MediaType::Video`), the same second the bar is drawn from. mpv's own
/// launch lag is therefore not accounted for; `mpv_ipc::get_property(pid, "time-pos")` (used by
/// `pin_playback::freeze_the_hover`, not here) would close that gap if it ever matters.
fn wanted_stream(box_: ScreenRegion) -> Option<Wanted> {
    if current_media_type() != Some(MediaType::Video) {
        return None;
    }

    let (path, _) = pinned_media_owner()?;

    let started =
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.transport.started))??;
    let at = pinned_playhead()?;

    Some(Wanted {
        key: StreamKey {
            path,
            started: started.0,
            side: bubble_side(box_),
        },
        at,
    })
}

/// Whether a stream's decode child is still running (`try_wait` == `Ok(None)`); a test stand-in with
/// no child counts as alive (`Running::child`).
fn alive(running: &mut Running) -> bool {
    match running.child.as_mut() {
        Some(child) => matches!(child.try_wait(), Ok(None)),
        None => true,
    }
}

/// Whether the film the stream is reading is still the pin's current file (`pinned_media_owner`).
///
/// Checked by path because the file changes under a collapsed bubble (a pin walk): a frame of the
/// previous film must not stay as this bubble's picture (`settle`).
fn the_film_the_pin_shows_is(path: &Path) -> bool {
    pinned_media_owner().is_some_and(|(pinned, _)| pinned.as_path() == path)
}

/// Begin a stream for `wanted`; returns `Stream::Refused` when the command cannot be resolved or
/// spawned, so the key is not retried every tick.
fn start(wanted: Wanted) -> Stream {
    // Tests start no process: a test build notes the ask (film, second, side) in `NOTED_STREAMS` and
    // returns `Refused`, leaving the bubble on its still (same rule as `mpv_ipc::deliver`).
    #[cfg(test)]
    {
        if let Ok(mut noted) = NOTED_STREAMS.lock() {
            noted.push((wanted.key.path.clone(), wanted.at, wanted.key.side));
        }
        Stream::Refused(wanted.key)
    }

    #[cfg(not(test))]
    {
        let (program, args, paced) = stream_command(&wanted.key.path, wanted.at, wanted.key.side);
        if program.as_os_str().is_empty() {
            // No program can write these frames: keep the still, refuse the key so no process is
            // asked for next tick (`stream_command`).
            return Stream::Refused(wanted.key);
        }

        let spawned = engine_processes::hidden_command(&program)
            .args(&args)
            .stdin(Stdio::null())
            .stdout(Stdio::piped())
            .stderr(Stdio::null())
            .spawn();

        let Ok(mut child) = spawned else {
            return Stream::Refused(wanted.key);
        };
        let _ = engine_processes::adopt(child.id());

        let Some(stdout) = child.stdout.take() else {
            let _ = child.kill();
            return Stream::Refused(wanted.key);
        };

        let latest = Arc::new(Mutex::new(None));
        let reader = Arc::clone(&latest);
        let side = wanted.key.side;
        // Reader thread owns the stdout read end; `end` kills `child`. A stream process is this app's
        // own, never the on-screen player: `mpv_stream_args` passes no IPC pipe name, and `mpv_ipc`'s
        // pid lookup would refuse it anyway (`held_player`).
        std::thread::spawn(move || read_frames(stdout, side, paced, reader));

        Stream::Running(Running {
            child: Some(child),
            key: wanted.key,
            latest,
        })
    }
}

/// Pick the decode command for `path`: the film's own player where it can write frames (`mpv` on the
/// mpv route), otherwise `ffmpeg`; returns `(program, args, paced)`.
///
/// WHY mpv: an mpv pin's frames decode in mpv itself with the same `lavfi` graph libavfilter gives
/// ffmpeg, so its bubble spawns no `ffmpeg.exe` (`video_hw::mpv_program_for_the_stream`,
/// `video_route`).
///
/// `paced` is true only for mpv: ffmpeg gets `-re` so its reader only keeps the newest frame; mpv's
/// encode mode runs unclocked and `read_frames` sleeps each frame interval itself.
#[cfg_attr(test, allow(dead_code))] // test-only: test `start` returns `Stream::Refused` before this
fn stream_command(path: &Path, at: f64, side: u32) -> (PathBuf, Vec<String>, bool) {
    if video_route(path) == VideoRoute::Mpv {
        if let Some(program) = video_hw::mpv_program_for_the_stream() {
            return (program, mpv_stream_args(path, at, side), true);
        }
    }

    // No `ffmpeg.exe` on this machine means no stream can start; the bubble keeps its still. Asking
    // first avoids spawning a process for a missing name (`crate::formats::codecs::ffmpeg_program`).
    if let Some(program) = crate::formats::codecs::ffmpeg_program() {
        return (program, stream_args(path, at, side), false);
    }

    (PathBuf::new(), Vec::new(), false)
}

/// mpv command that writes the film's frames from `at`, cover-cut to the bubble's `side × side`
/// square, as raw BGRA on stdout.
///
/// Mirrors `stream_args` in mpv's spelling: no config or default key bindings, no sound (`--aid=no`,
/// `--ao=null` = ffmpeg `-an`), no window (`--vo=lavc` encodes to `--o=- --of=rawvideo --ovc=rawvideo`),
/// and `format=bgra` in the graph instead of `-pix_fmt bgra`.
/// GOTCHA: `reset_sar=true` is a scale-filter option mpv's `lavfi` bridge (vf2) does not carry, so the
/// graph uses `setsar=1` after the cover scale instead — same statement, the cover weighed in
/// square-pixel space (`stream_args`).
#[cfg_attr(test, allow(dead_code))] // reached only from `stream_command`
fn mpv_stream_args(path: &Path, at: f64, side: u32) -> Vec<String> {
    let mut args = vec![
        path.to_string_lossy().into_owned(),
        "--no-config".to_string(),
        "--no-input-default-bindings".to_string(),
        // No sound: the on-screen player owns the audio; a second copy would double it.
        "--aid=no".to_string(),
        "--ao=null".to_string(),
        // No window: output goes to stdout as rawvideo.
        "--vo=lavc".to_string(),
    ];

    // Same rule as `src/ui/preview_window/video_launch.rs::mpv_args`: at second 0 emit no `--start`
    // rather than `--start=0`. Begun at a second, emit it.
    if at > 0.0 {
        args.push(format!("--start={at:.3}"));
    }

    args.push(format!(
        "--vf=lavfi=[scale={side}:{side}:force_original_aspect_ratio=increase,setsar=1,crop={side}:{side},format=bgra,fps={BUBBLE_STREAM_FPS}]"
    ));
    args.push("--o=-".to_string());
    args.push("--of=rawvideo".to_string());
    args.push("--ovc=rawvideo".to_string());

    args
}

/// ffmpeg command that decodes a frame stream from `at`, cover-cut to the bubble's `side × side`
/// square at `BUBBLE_STREAM_FPS`, as raw BGRA on stdout.
///
/// ORDER: `-ss` and `-re` precede `-i` because both are input options: `-ss` before `-i` seeks in the
/// index instead of decoding from 0; `-re` reads at the recorded rate (without it ffmpeg decodes as
/// fast as disk allows and the `fps` filter drops all but 1 in 25 frames).
///
/// Scale/crop match every other bubble picture (`pin_bubble::grab_video_frame`): cover-fill the square
/// the circle is inscribed in, then crop the middle. `reset_sar=true` makes the cover scale weigh the
/// frame in square-pixel space (a 9:16-pixel film is a portrait picture; its middle is not its square
/// frame's middle) while `force_original_aspect_ratio=increase` stays proportional — one scale both
/// covers and squares, where normalising first cost a second scale
/// (`src/ui/preview_window/pin_bubble.rs::grab_a_frame`).
fn stream_args(path: &Path, at: f64, side: u32) -> Vec<String> {
    let mut args: Vec<String> = Vec::new();

    args.extend(
        [
            "-ss".to_string(),
            format!("{at:.3}"),
            "-re".to_string(),
            "-i".to_string(),
            path.to_string_lossy().into_owned(),
            // No sound: the on-screen player owns the audio.
            "-an".to_string(),
            "-vf".to_string(),
            // reset_sar: the cover scale carries the ratio so the crop happens in square-pixel space —
            // a 9:16-pixel film is portrait; its middle is not its frame's middle.
            format!(
                "scale={side}:{side}:force_original_aspect_ratio=increase:reset_sar=true,crop={side}:{side},fps={BUBBLE_STREAM_FPS}"
            ),
            // Raw BGRA: the bubble paints these bytes directly, no encode/decode across the pipe
            // (`pin_bubble::grab_video_frame`).
            "-f".to_string(),
            "rawvideo".to_string(),
            "-pix_fmt".to_string(),
            "bgra".to_string(),
            "-".to_string(),
        ],
    );

    args
}

/// Read raw frames from the decode child, storing only the newest whole frame in `latest`.
///
/// CONTRACT: reads exactly `side * side * 4` bytes per frame (rawvideo has no framing; `stream_args`);
/// stores only the newest frame, because the paint only cares where the film is now.
///
/// Pacing (`paced`): ffmpeg gets `-re` and self-paces; mpv's encode mode runs unclocked, so each
/// frame after the first waits out `BUBBLE_STREAM_FPS` on an absolute grid (`the_next_frames_due`):
/// a late wake does not stretch the clock and a stall resets the grid rather than bursting. The
/// child blocks on a full pipe between frames, bounding its decode.
///
/// On exit (child gone, film ended) the slot is cleared and `BUBBLE_FRAME_READY` raised: a stale last
/// frame would look like a stopped film still playing; the bubble falls back to its still (a film
/// frame plus its mark, `pin_bubble::bubble_art`).
#[cfg_attr(test, allow(dead_code))] // test-only: test `start` returns `Stream::Refused` before this
fn read_frames(stdout: ChildStdout, side: u32, paced: bool, latest: Arc<Mutex<Option<Vec<u8>>>>) {
    use std::io::Read;

    let mut reader = stdout;
    let size = side as usize * side as usize * 4;
    let mut frame = vec![0u8; size];
    let interval = Duration::from_secs_f64(1.0 / f64::from(BUBBLE_STREAM_FPS));
    let mut due: Option<Instant> = None;

    loop {
        if paced {
            if let Some(at) = due {
                let now = Instant::now();
                if at > now {
                    std::thread::sleep(at - now);
                }
            }
        }

        if reader.read_exact(&mut frame).is_err() {
            break;
        }

        if let Ok(mut slot) = latest.lock() {
            *slot = Some(frame.clone());
        }

        // Wake the loop to repaint: a new frame is showing, and no other bubble input (muted bars,
        // held film) would schedule a repaint (`BUBBLE_FRAME_READY`, `bubble_bars_are_moving`).
        BUBBLE_FRAME_READY.store(true, Ordering::Release);

        if paced {
            due = Some(the_next_frames_due(due, Instant::now(), interval));
        }
    }

    if let Ok(mut slot) = latest.lock() {
        *slot = None;
    }
    BUBBLE_FRAME_READY.store(true, Ordering::Release);
}

/// Next due time on the `interval` grid: `due + interval` if still ahead of `now`, else `now + interval`
/// (a stall resets the cadence instead of bursting to catch up; `read_frames`).
#[cfg_attr(test, allow(dead_code))] // reached only from `read_frames`
fn the_next_frames_due(due: Option<Instant>, now: Instant, interval: Duration) -> Instant {
    match due {
        Some(at) if at + interval > now => at + interval,
        _ => now + interval,
    }
}

/// End a stream: kill the child if any, reap it on a detached thread (an unbounded wait must not run
/// on the loop thread), clear the frame slot and raise `BUBBLE_FRAME_READY` (`latest_frame`).
fn end(mut running: Running) {
    if let Some(mut child) = running.child.take() {
        let _ = child.kill();
        // Detached thread owns the child and closes its handle after `wait`; neither handle nor wait
        // stays on the caller's thread.
        let _ = std::thread::Builder::new()
            .name("bubble-stream-reap".to_string())
            .spawn(move || {
                let _ = child.wait();
            });
    }

    if let Ok(mut slot) = running.latest.lock() {
        *slot = None;
    }
    BUBBLE_FRAME_READY.store(true, Ordering::Release);
}

/// Store `stream` in `STREAM`. Does not raise `BUBBLE_FRAME_READY`: repaint signalling belongs to
/// the caller (`end`, `refuse`); a store of an unchanged live stream needs none.
fn hold(stream: Stream) {
    if let Ok(mut slot) = STREAM.lock() {
        *slot = Some(stream);
    }
}

/// Refuse `key`: nothing is running, and this film at this player run is not asked again (module
/// doc); raises `BUBBLE_FRAME_READY` so the bubble repaints to its still.
fn refuse(key: StreamKey) {
    BUBBLE_FRAME_READY.store(true, Ordering::Release);
    hold(Stream::Refused(key));
}

/// Test stand-in: stream asks noted by a test build, as (film, second, side) (`start`).
#[cfg(test)]
static NOTED_STREAMS: Mutex<Vec<(PathBuf, f64, u32)>> = Mutex::new(Vec::new());

/// Drain the noted stream asks (`NOTED_STREAMS`).
#[cfg(test)]
pub(super) fn take_noted_streams() -> Vec<(PathBuf, f64, u32)> {
    NOTED_STREAMS
        .lock()
        .map(|mut noted| std::mem::take(&mut *noted))
        .unwrap_or_default()
}

/// Reset all stream state for a test: end a running stand-in, drain noted asks, clear the stood-in
/// live frame. Used by `src/ui/preview_window/tests/pin_bubble_art.rs` and
/// `src/ui/preview_window/tests/video_transport.rs`.
#[cfg(test)]
pub(super) fn stand_no_stream() {
    if let Ok(mut slot) = STREAM.lock() {
        if let Some(Stream::Running(running)) = slot.take() {
            end(running);
        }
    }
    take_noted_streams();
    stand_live_frame(None);
}

/// Stand in a live stream with one landed frame for tests (`start` starts no process in a test
/// build), so a test can exercise what a bubble does when a stream stops.
///
/// The caller supplies the key: `path`, `started` (the pin transport's launch instant), `side` — a
/// matching `StreamKey` makes the next `settle` treat it as the wanted stream.
#[cfg(test)]
pub(super) fn stand_a_running_stream(path: PathBuf, started: Instant, side: u32, frame: Vec<u8>) {
    if let Ok(mut slot) = STREAM.lock() {
        if let Some(Stream::Running(running)) = slot.take() {
            end(running);
        }
        *slot = Some(Stream::Running(Running {
            child: None,
            key: StreamKey {
                path,
                started,
                side,
            },
            latest: Arc::new(Mutex::new(Some(frame))),
        }));
    }
}

/// Stand in the frame `latest_frame` answers with for paint-only tests (tests start no process;
/// `latest_frame`).
#[cfg(test)]
pub(super) fn stand_live_frame(frame: Option<(Vec<u8>, u32)>) {
    if let Ok(mut stood_in) = STOOD_IN_FRAME.lock() {
        *stood_in = frame;
    }
}

/// Current stand-in frame (`stand_live_frame`).
#[cfg(test)]
fn stood_in_frame() -> Option<(Vec<u8>, u32)> {
    STOOD_IN_FRAME.lock().ok().and_then(|frame| frame.clone())
}

/// Test stand-in frame slot (`stand_live_frame`).
#[cfg(test)]
static STOOD_IN_FRAME: Mutex<Option<(Vec<u8>, u32)>> = Mutex::new(None);

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;

    /// CONTRACT: `stream_args` emits `-ss <at:.3> -re -i <path> -an -vf <cover scale with reset_sar +
    /// crop + fps=25> -f rawvideo -pix_fmt bgra -`.
    #[test]
    fn the_command_reads_the_film_from_the_second_the_player_is_at_cut_to_the_bubbles_square() {
        let film = PathBuf::from("a-film-a-bubble-shows-playing.mkv");

        assert_eq!(
            stream_args(&film, 92.5, 44),
            [
                "-ss",
                "92.500",
                // `-re` right after `-ss`: both are input options (`stream_args`).
                "-re",
                "-i",
                "a-film-a-bubble-shows-playing.mkv",
                // No sound: the on-screen player owns audio.
                "-an",
                "-vf",
                "scale=44:44:force_original_aspect_ratio=increase:reset_sar=true,crop=44:44,fps=25",
                "-f",
                "rawvideo",
                "-pix_fmt",
                "bgra",
                "-",
            ]
            .into_iter()
            .map(String::from)
            .collect::<Vec<String>>(),
            "the command is the one the spec settles on, and every part of it is what makes a \
             second decode of a film cheap enough to sit behind a bubble"
        );

        // Square-pixel space: `reset_sar` lets the cover's own scale carry the ratio, so the film is
        // weighed at its displayed shape, not its frame's; the graph must contain exactly one scale.
        let vf = stream_args(&film, 92.5, 44)
            .into_iter()
            .skip_while(|arg| arg != "-vf")
            .nth(1)
            .expect("the stream names a chain");
        assert_eq!(
            vf.matches("scale=").count(),
            1,
            "one scale, not a normalise and then a cover: {vf}"
        );
        assert!(
            vf.contains("force_original_aspect_ratio=increase:reset_sar=true"),
            "the ratio rides the cover's scale, so the square is cut in square-pixel space: {vf}"
        );
    }

    /// CONTRACT (`the_next_frames_due`): a late frame stays on the interval grid rather than stretching
    /// the clock by overshoot; a stall of a full interval restarts the grid at `now + interval` rather
    /// than bursting frames to catch up.
    #[test]
    fn a_paced_stream_holds_its_frames_to_a_grid() {
        let start = Instant::now();
        let interval = Duration::from_millis(40);

        let first = the_next_frames_due(None, start, interval);
        assert_eq!(first, start + interval);

        let late = start + Duration::from_millis(42);
        assert_eq!(
            the_next_frames_due(Some(first), late, interval),
            start + interval * 2,
            "a late wake stays on the grid rather than stretching the stream's clock"
        );

        let stalled = start + Duration::from_millis(200);
        assert_eq!(
            the_next_frames_due(Some(start + interval * 2), stalled, interval),
            stalled + interval,
            "a stall resets the cadence rather than bursting the frames that follow"
        );
    }

    /// CONTRACT (`settle`): an external-player film is streamed only while the pin is a bubble and the
    /// film is playing, on either player; nothing is asked for other kinds, paused playback, or no
    /// bubble box. Tests assert the ask (film, second, side, count), not a child (`start`).
    #[test]
    fn a_film_a_player_is_drawing_is_read_beside_it_while_it_plays() {
        let _room = the_room_to_itself();
        let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let previous_pin = take_pin_for_a_test();
        stand_no_stream();
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

        let a_pin_playing_a_film = |at: f64| {
            let mut pin = PinnedPreview {
                bound: Some(64),
                content: (100, 100, 164, 164),
                chrome: PinChrome::always(),
                ..PinnedPreview::for_test()
            };
            pin.path = PathBuf::from("a-film-a-bubble-shows-playing.mkv");
            pin.transport.begun(at, true, false);
            pin
        };
        stand_pin(Some(a_pin_playing_a_film(30.0)));

        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::Video;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }

        let box_ = (300, 300, 364, 364);

        settle(true, Some(box_));
        let asked = take_noted_streams();
        assert_eq!(asked.len(), 1, "a playing film is read beside its player");
        let (film, at, side) = &asked[0];
        assert_eq!(film, &PathBuf::from("a-film-a-bubble-shows-playing.mkv"));
        assert!(
            *at >= 30.0,
            "from the second the player is at ({at}) rather than from the top of the film: a \
             bubble shows where the film is now"
        );
        assert_eq!(
            *side, 44,
            "and cut to the circle's own side on this display"
        );

        // Same tick again: an already-running stream is not begun again (a tick must not spawn a process).
        settle(true, Some(box_));
        assert!(
            take_noted_streams().is_empty(),
            "a stream that is already the one wanted is left exactly as it is"
        );

        // Paused film: no stream is asked for (its bubble shows the held frame or the still).
        settle(false, Some(box_));
        settle(false, None);
        assert!(
            take_noted_streams().is_empty(),
            "a paused film is not read: its picture is where it stopped, and that is the still's"
        );

        // Fresh player launch (level change, seek, loop) is a new `started` -> new `StreamKey` -> new stream.
        stand_pin(Some(a_pin_playing_a_film(31.0)));
        settle(true, Some(box_));
        assert_eq!(
            take_noted_streams().len(),
            1,
            "a player begun again is read again, from the second it was begun at"
        );

        // mpv route streams the same way: no player window is moved into the bubble; the bubble paints
        // the picture itself.
        stand_mpv_in(Some(true));
        stand_video_engine_in(Some((VideoEngine::Mpv, true)));
        stand_pin(Some(a_pin_playing_a_film(32.0)));
        settle(true, Some(box_));
        assert_eq!(
            take_noted_streams().len(),
            1,
            "a film mpv is drawing is read beside it, because mpv can be told nothing and asked \
             for no picture"
        );
        stand_mpv_in(Some(false));
        stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

        // Non-video media is never streamed.
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            if let Some(media) = current.as_mut() {
                media.media_type = MediaType::StaticImage;
            }
        }
        settle(true, Some(box_));
        assert!(
            take_noted_streams().is_empty(),
            "a still is not read beside anything"
        );

        stand_no_stream();
        stand_pin(previous_pin);
        stand_video_engine_in(None);
        stand_mpv_in(None);
        stand_ffplay_in(None);
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = previous_media;
        }
    }

    /// CONTRACT (`settle`/`Stream::Held`): a paused film holds the frame it stopped on across every
    /// pause tick (not the older collapse still).
    /// The frame is dropped when: the film resumes (new stream, held frame gone), another film is under
    /// the bubble, the bubble is off screen (`box == None`), or a held frame's film no longer matches
    /// the pin (walk).
    #[test]
    fn a_film_paused_while_collapsed_is_left_on_the_frame_it_stopped_on() {
        let _room = the_room_to_itself();
        let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let previous_pin = take_pin_for_a_test();
        // `settle` also stores the held frame in `BUBBLE_FRAME` (`keep_bubble_frame`); save and restore
        // that slot so later tests are not polluted.
        let previous_still = BUBBLE_FRAME.lock().ok().and_then(|mut frame| frame.take());
        stand_no_stream();
        stand_ffplay_in(Some(true));
        stand_mpv_in(Some(false));
        stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));

        let film = PathBuf::from("a-film-a-bubble-shows-playing.mkv");
        let mut pin = PinnedPreview {
            bound: Some(64),
            content: (100, 100, 164, 164),
            chrome: PinChrome::always(),
            ..PinnedPreview::for_test()
        };
        pin.path = film.clone();
        pin.transport.begun(30.0, true, false);
        stand_pin(Some(pin));

        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::Video;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }

        // Stand in the exact stream `settle` would want: same path, same `started` instant, same side
        // (`stand_a_running_stream`).
        let box_ = (300, 300, 364, 364);
        let side = bubble_side(box_);
        let started = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.transport.started))
            .flatten()
            .expect("the pin's player was begun")
            .0;
        let frame = vec![0x5a; side as usize * side as usize * 4];
        stand_a_running_stream(film.clone(), started, side, frame.clone());

        // Playing: the stood-in stream matches the wanted key and is left alone.
        settle(true, Some(box_));
        assert_eq!(latest_frame(), Some((frame.clone(), side)));
        assert!(
            take_noted_streams().is_empty(),
            "a stream that is already the one wanted is left exactly as it is"
        );

        // Pause: bubble still on screen, film not playing -> the frame it stopped on is `latest_frame`.
        settle(false, Some(box_));
        assert_eq!(
            latest_frame(),
            Some((frame.clone(), side)),
            "a paused film's bubble shows the frame the film was at, not the still the collapse \
             grabbed half an hour before it"
        );

        // Pause persists across ticks: held frame stays.
        settle(false, Some(box_));
        settle(false, Some(box_));
        assert_eq!(
            latest_frame(),
            Some((frame.clone(), side)),
            "the frame a film stopped on is held for as long as the film is stopped"
        );

        // Resume: new decode is asked; the held frame is dropped.
        settle(true, Some(box_));
        assert_eq!(
            take_noted_streams().len(),
            1,
            "a paused film let go of is read again, from the second it is let go at"
        );
        assert!(
            latest_frame().is_none(),
            "and the held frame goes with the pause: what is playing is a stream, not a still"
        );

        // Another film under the bubble: a frame read beside the old film is not its picture.
        stand_a_running_stream(
            PathBuf::from("another-film.mkv"),
            started,
            side,
            frame.clone(),
        );
        settle(false, Some(box_));
        assert!(
            latest_frame().is_none(),
            "a frame read beside another film is not this bubble's picture"
        );

        // Bubble off screen (`box == None`, put away to taskbar): nothing kept.
        stand_a_running_stream(film.clone(), started, side, frame.clone());
        settle(false, None);
        assert!(
            latest_frame().is_none(),
            "a circle nobody is looking at keeps no frame"
        );

        // A held frame whose film is no longer the pin's (walk landed on another file) is dropped.
        stand_a_running_stream(film, started, side, frame.clone());
        settle(false, Some(box_));
        assert_eq!(latest_frame(), Some((frame, side)), "the pause holds it");
        let mut walked = take_pin_for_a_test().expect("the pin is up");
        walked.path = PathBuf::from("another-film.mkv");
        stand_pin(Some(walked));
        settle(false, Some(box_));
        assert!(
            latest_frame().is_none(),
            "a held frame of another film is not this bubble's picture"
        );

        stand_no_stream();
        if let Ok(mut still) = BUBBLE_FRAME.lock() {
            *still = previous_still;
        }
        stand_pin(previous_pin);
        stand_video_engine_in(None);
        stand_mpv_in(None);
        stand_ffplay_in(None);
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = previous_media;
        }
    }
}
