//! JSON IPC client for a running mpv: fire-and-forget commands and bounded property reads over
//! mpv's named pipe.
//!
//! WHY: mpv is the only player here that can be commanded while it plays, which is why the mpv
//! road exists apart from FFmpeg's player (`src/ui/preview_window/video_hw.rs::video_route`):
//! volume, seek, pause, track step and ontop are JSON lines down a named pipe, not a player
//! ended and begun again.
//!
//! Commands are fire-and-forget: open `\\.\pipe\<name>`, write one newline-terminated JSON line,
//! drop the handle. No reader thread and no parsed reply; every command carries `"async":true`.
//! The app asserts what it already knows (sidecar from the filesystem, level from the pin).
//!
//! Reads are the player's own facts the app cannot assert:
//! - `time-pos` and `vo-configured` for the frozen hover frame and the presented hosted frame
//!   (`src/ui/preview_window/pin_playback.rs::freeze_the_hover`,
//!   `src/ui/preview_window/pin_film_host.rs::the_hosted_frame_is_presented`).
//! - `duration` once per mpv pid when the probe found no length
//!   (`src/ui/preview_window/pin_playback.rs::settle_pin_duration`).
//! - Node properties `video-params` and `osd-dimensions` for picture geometry
//!   (`src/ui/preview_window/pin_film_thumbnail.rs::{the_players_picture_size, the_outputs_area}`).
//! - The six audio answers (`aid`, `audio-device`, `current-ao`, `audio-out-params`, `volume`,
//!   `mute`) for the playback trace and audio guard
//!   (`src/ui/preview_window/playback_trace.rs::ask_the_engine`).
//!
//! Every read is bounded: issued on the calling thread, answered only from bytes already on the
//! pipe via `PeekNamedPipe`, never waiting past its deadline (`READ_WAIT` = 10 ms for the answer;
//! open patience is per caller).
//!
//! `CURRENT_PIPE` remembers a launch's pipe name and `--aid=no` state against the player's pid
//! until `forget_pipe` on kill, resident end, or pinned replacement (see `HeldPlayer`,
//! `next_pipe_name`). A launch at volume 0 has no audio track, so the first level above 0 asks
//! `aid` back to `auto` (`set_volume`).

use std::os::windows::io::AsRawHandle;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;

use windows::Win32::Foundation::{BOOL, HANDLE};

// GOTCHA: `Win32_System_Pipes` is enabled and the `windows` crate does export `PeekNamedPipe`
// (returning `windows_core::Result<()>`); this raw extern keeps the direct `BOOL` signature and
// non-optional out-pointers that `the_answer_to` calls. kernel32 is already loaded in every
// process, so this is a link declaration, not a dependency or feature requirement.
#[link(name = "kernel32")]
extern "system" {
    // Raw declaration: `PeekNamedPipe(pipe, buffer, size, read, available, left)` copies up to
    // `size` bytes of what is already in the pipe without consuming; `left` is null.
    fn PeekNamedPipe(
        pipe: HANDLE,
        buffer: *mut std::ffi::c_void,
        size: u32,
        read: *mut u32,
        available: *mut u32,
        left: *mut u32,
    ) -> BOOL;
}

/// Pipe name unique to one launch in this app run: `rust-hover-preview-mpv-<app pid>-<counter>`.
///
/// The counter rather than the player's pid because the name is built into `mpv_args` before
/// the player process exists (`src/ui/preview_window/video_launch.rs::mpv_args`). The app's own
/// pid disambiguates runs: the counter restarts at 1, so a leftover mpv from a killed run could
/// hold the new run's first name, answer its lines, and make `deliver` report success for a
/// command the visible player never heard.
pub(super) fn next_pipe_name() -> String {
    static NEXT: AtomicU64 = AtomicU64::new(1);
    format!(
        "rust-hover-preview-mpv-{}-{}",
        std::process::id(),
        NEXT.fetch_add(1, Ordering::Relaxed)
    )
}

/// Record of the one mpv player this app currently holds: pid, pipe name, and whether its launch
/// selected no audio track.
///
/// `audio_off` mirrors `--aid=no` from `src/ui/preview_window/video_launch.rs::mpv_args` (level 0
/// -> `mpv_launched_without_audio`). A level moved above 0 on such a player has no track to be
/// heard through until `aid` is asked back to `auto` (`set_volume`, `ask_for_a_track`); the flag
/// clears only after that ask lands, so a drag does not re-ask on every step.
///
/// INVARIANT: pid, pipe and audio_off are replaced together by `remember_pipe` and dropped
/// together by `forget_pipe`; no stale record survives into a replacement player.
#[derive(Clone)]
struct HeldPlayer {
    pid: u32,
    /// Pipe name without the `\\.\pipe\` prefix added by `deliver`/`deliver_within`.
    pipe: String,
    /// True while the launch gave the player no audio track (`--aid=no`); first level above 0
    /// asks it back (`set_volume`).
    audio_off: bool,
}

/// The single mpv player this app holds a pipe to, if any.
/// INVARIANT: at most one `HeldPlayer` slot; `remember_pipe` overwrites it and `forget_pipe`
/// clears only when the pid matches, so a late forget of a retired pid cannot drop its
/// replacement.
static CURRENT_PIPE: Mutex<Option<HeldPlayer>> = Mutex::new(None);

/// Record `pid`'s pipe and launch audio state (`HeldPlayer`), overwriting any previous player.
pub(super) fn remember_pipe(pid: u32, name: &str, audio_off: bool) {
    if let Ok(mut slot) = CURRENT_PIPE.lock() {
        *slot = Some(HeldPlayer {
            pid,
            pipe: name.to_string(),
            audio_off,
        });
    }
}

/// Clear `CURRENT_PIPE` iff it holds `pid`. Callers: process kill
/// (`src/ui/preview_window/video_playback.rs::kill_player_process`), resident end/exit
/// (`src/ui/preview_window/mpv_resident.rs::{end, serve, tick}`), and pinned relaunch before the
/// replacement is remembered (`src/ui/preview_window/pin_playback.rs::restart_pinned_player`).
pub(super) fn forget_pipe(pid: u32) {
    if let Ok(mut slot) = CURRENT_PIPE.lock() {
        if slot.as_ref().is_some_and(|held| held.pid == pid) {
            *slot = None;
        }
    }
}

/// Clone of the held record for `pid`, or `None` if `pid` is not the held player.
/// INVARIANT: returns a clone so callers never hold `CURRENT_PIPE` across pipe I/O.
fn held_player(pid: u32) -> Option<HeldPlayer> {
    CURRENT_PIPE
        .lock()
        .ok()
        .and_then(|slot| slot.as_ref().filter(|held| held.pid == pid).cloned())
}

/// Whether `pid` has an mpv IPC pipe held at all (`CURRENT_PIPE` matches it).
///
/// CONTRACT: `false` for FFmpeg's player (no pipe). Callers then skip property reads and treat
/// the source being up as the whole proof of a picture
/// (`src/ui/preview_window/pin_film_host.rs::the_hosted_frame_is_up`).
pub(super) fn answers_properties(pid: u32) -> bool {
    held_player(pid).is_some()
}

/// Send `line` to the held player behind `pid`; `false` if no player is held or delivery fails.
fn write(pid: u32, line: String) -> bool {
    let Some(held) = held_player(pid) else {
        return false;
    };
    deliver(&held.pipe, line)
}

/// `write` with an open/retry deadline `within` (`deliver_within`); `false` if no player is held.
fn write_within(pid: u32, line: String, within: std::time::Duration) -> bool {
    let Some(held) = held_player(pid) else {
        return false;
    };
    deliver_within(&held.pipe, line, within)
}

/// Delivery attempts per line (`PIPE_OFFERS`) and sleep between failed opens (`PIPE_OFFER_WAIT`,
/// UNIT: 1 ms).
///
/// GOTCHA: mpv serves one client at a time and frees the next pipe instance shortly after the
/// previous client closes, so two back-to-back lines — the rewind's `seek_absolute` +
/// `set_paused` pair (`src/ui/preview_window/video_hw.rs::video_loop_tick`) — can see the second
/// open refused with `ERROR_PIPE_BUSY`. Measured on mpv 0.41.0: 60 back-to-back pairs had the
/// second line refused a few times, none with a 1 ms gap. Only a busy open sleeps; an exhausted
/// delivery is dropped rather than blocking the caller's thread. A coalesced level is re-sent on
/// the next tick or by the release settle
/// (`src/ui/preview_window/pin_chrome_layout.rs::{flush_pin_volume_level, settle_pin_volume}`).
const PIPE_OFFERS: usize = 3;
const PIPE_OFFER_WAIT: std::time::Duration = std::time::Duration::from_millis(1);

/// Win32 `ERROR_PIPE_BUSY` (231): every pipe instance is in use; `deliver` retries it.
const ERROR_PIPE_BUSY: i32 = 231;

/// Win32 `ERROR_FILE_NOT_FOUND` (2): mpv has not created its IPC pipe yet (40–211 ms after
/// spawn on mpv 0.41.0; `src/ui/preview_window/mpv_resident.rs::PIPE_UP_WAIT`); retried by
/// `deliver_within`.
const ERROR_FILE_NOT_FOUND: i32 = 2;

/// Win32 `ERROR_PIPE_NOT_CONNECTED` (233): the pipe name exists but mpv has no listener attached
/// yet; retried by `deliver_within`.
const ERROR_PIPE_NOT_CONNECTED: i32 = 233;

/// Write one newline-terminated command line to `\\.\pipe\<name>` and close it.
///
/// CONTRACT: `false` if the pipe cannot be opened (no player), the write fails, or
/// `ERROR_PIPE_BUSY` persists past `PIPE_OFFERS`; busy is retried because the caller's line is
/// otherwise lost (e.g. the rewind's second line). A dropped line is re-sent next tick or at the
/// release settle (`src/ui/preview_window/pin_chrome_layout.rs::flush_pin_volume_level`).
///
/// `#[cfg(test)]`: unless `WRITE_TO_A_REAL_PIPE` is set, push `line` to `NOTED` and return
/// `true` so the suite opens no pipe.
///
/// WHY one path: the bytes the app writes and the bytes the ignored real-mpv tests write are the
/// same code. A missing trailing newline was previously invisible to string-asserting tests and
/// is caught by `a_real_mpv_quits_on_the_line_this_app_writes`.
fn deliver(name: &str, line: String) -> bool {
    #[cfg(test)]
    if !WRITE_TO_A_REAL_PIPE.load(Ordering::Acquire) {
        if let Ok(mut noted) = NOTED.lock() {
            noted.push(line);
        }
        return true;
    }

    use std::io::Write;
    let path = format!(r"\\.\pipe\{name}");
    let mut offers = PIPE_OFFERS;
    loop {
        offers -= 1;
        match std::fs::OpenOptions::new().write(true).open(&path) {
            Ok(mut pipe) => return pipe.write_all(line.as_bytes()).is_ok(),
            Err(error) if offers > 0 && error.raw_os_error() == Some(ERROR_PIPE_BUSY) => {
                std::thread::sleep(PIPE_OFFER_WAIT);
            }
            Err(_) => return false,
        }
    }
}

/// Whether a failed open is transient for `deliver_within` and `get_property_within`:
/// `ERROR_PIPE_BUSY`, `ERROR_FILE_NOT_FOUND`, or `ERROR_PIPE_NOT_CONNECTED`.
fn worth_offering_again(error: &std::io::Error) -> bool {
    matches!(
        error.raw_os_error(),
        Some(ERROR_PIPE_BUSY | ERROR_FILE_NOT_FOUND | ERROR_PIPE_NOT_CONNECTED)
    )
}

/// `deliver` with an open/retry deadline `within`, retrying transient errors
/// (`worth_offering_again`) until the pipe accepts the line or the deadline passes.
///
/// GOTCHA: mpv creates its IPC pipe 40–211 ms after spawn (measured on mpv 0.41.0: 40 ms warm
/// cache, 211 ms cold first run); before that `deliver` returns `false` with
/// `ERROR_FILE_NOT_FOUND`. Only the first `loadfile` of a freshly spawned resident wants this
/// patience (`src/ui/preview_window/mpv_resident.rs::serve`, `PIPE_UP_WAIT` = 120 ms); other
/// command writes want the immediate answer.
///
/// WHY not a probe connection: mpv serves one client at a time, so an opened probe would hold
/// the single instance the real write then waits behind. Retrying the write itself costs the same
/// opens and lands as soon as the pipe is listening.
///
/// CONTRACT: same `#[cfg(test)]` noting as `deliver`; `false` on timeout, non-transient error, or
/// a failed write.
fn deliver_within(name: &str, line: String, within: std::time::Duration) -> bool {
    #[cfg(test)]
    if !WRITE_TO_A_REAL_PIPE.load(Ordering::Acquire) {
        if let Ok(mut noted) = NOTED.lock() {
            noted.push(line);
        }
        return true;
    }

    use std::io::Write;
    let path = format!(r"\\.\pipe\{name}");
    let deadline = std::time::Instant::now() + within;
    loop {
        match std::fs::OpenOptions::new().write(true).open(&path) {
            Ok(mut pipe) => return pipe.write_all(line.as_bytes()).is_ok(),
            Err(error) if worth_offering_again(&error) && std::time::Instant::now() < deadline => {
                std::thread::sleep(PIPE_OFFER_WAIT);
            }
            Err(_) => return false,
        }
    }
}

/// Test-build switch: when true, `deliver`/`deliver_within` write real pipes instead of noting.
/// Set only by the `#[ignore]` real-mpv tests via `write_to_a_real_pipe`, which must run one at
/// a time because the flag and `NOTED` are process-global.
#[cfg(test)]
static WRITE_TO_A_REAL_PIPE: std::sync::atomic::AtomicBool =
    std::sync::atomic::AtomicBool::new(false);

/// Toggle real pipe writes in test builds (`WRITE_TO_A_REAL_PIPE`).
#[cfg(test)]
pub(super) fn write_to_a_real_pipe(real: bool) {
    WRITE_TO_A_REAL_PIPE.store(real, Ordering::SeqCst);
}

/// Set mpv's `volume` property to `level` (UNIT: percent 0..=100, the pin knob's scale).
///
/// ORDER: write `volume` first; then, only if `level > 0` and `HeldPlayer::audio_off`, write
/// `aid=auto` (`ask_for_a_track`). A launch at level 0 uses `--aid=no`
/// (`src/ui/preview_window/video_launch.rs::mpv_args`), so a level alone moves a property nothing
/// plays through; asking the track first would briefly open audio at mpv's default volume. A
/// landed track ask clears `audio_off`, so later drag steps and the release settle send `volume`
/// alone. `level == 0` never asks for a track.
///
/// CONTRACT: `false` if no player is held, the `volume` write fails, or the track ask fails
/// (the volume write has then already landed; `audio_off` stays set so a retry asks again).
///
/// XREF: also the level rung of the audio guard ladder (`src/ui/preview_window/audio_guard.rs::tick`),
/// which re-asserts the guard level with this and then `set_muted(pid, false)`.
pub(super) fn set_volume(pid: u32, level: u32) -> bool {
    let Some(held) = held_player(pid) else {
        return false;
    };

    // GOTCHA: mpv's JSON IPC reads one message per newline; an unterminated line is ignored
    // (closing the pipe does not flush it), so every caller-built line ends in `\n` (see
    // `deliver`).
    if !write(
        pid,
        format!(r#"{{"command":["set_property","volume",{level}],"async":true}}"#) + "\n",
    ) {
        return false;
    }

    if level > 0 && held.audio_off {
        if !ask_for_a_track(pid) {
            return false;
        }
        // Track ask landed: clear `audio_off` only if `pid` is still the held player, so the rest
        // of the drag and the release settle send `volume` only.
        if let Ok(mut slot) = CURRENT_PIPE.lock() {
            if let Some(held) = slot.as_mut().filter(|held| held.pid == pid) {
                held.audio_off = false;
            }
        }
    }

    true
}

/// Ask mpv to select an audio track again: `set_property aid auto` (the value a launch with
/// audio leaves; this app names no track).
///
/// Callers: `set_volume` (first level above 0 on a player launched with `--aid=no`) and the audio
/// guard's `NoTrack` rung (`src/ui/preview_window/audio_guard.rs::tick`), which covers a running
/// player whose read answer has `aid == "no"`.
pub(super) fn ask_for_a_track(pid: u32) -> bool {
    write(
        pid,
        r#"{"command":["set_property","aid","auto"],"async":true}"#.to_string() + "\n",
    )
}

/// Ask mpv to reinitialise its audio output: `set_property audio-device auto`.
///
/// WHY: a runtime write to `audio-device` reloads the output, the cure for the audio guard's
/// `NoDevice` verdict (ladder rung 2, `src/ui/preview_window/audio_guard.rs::tick`). A first
/// `opening`-shaped read (driver present, no `audio-out-params`) asks again instead of writing;
/// the second consecutive read earns this write.
pub(super) fn ask_for_an_audio_device(pid: u32) -> bool {
    write(
        pid,
        r#"{"command":["set_property","audio-device","auto"],"async":true}"#.to_string() + "\n",
    )
}

/// Set mpv's own `mute` property to `muted`.
///
/// Caller: audio guard's `Silent` rung (`src/ui/preview_window/audio_guard.rs::tick`), issued as
/// `set_volume(pid, guard.volume) && set_muted(pid, false)`. No pin chrome writes mpv's mute:
/// the knob controls `volume`; this only clears a player-level mute the guard found.
pub(super) fn set_muted(pid: u32, muted: bool) -> bool {
    write(
        pid,
        format!(r#"{{"command":["set_property","mute",{muted}],"async":true}}"#) + "\n",
    )
}

/// Seek mpv to `seconds` (UNIT: seconds, 3 decimals) in absolute mode.
pub(super) fn seek_absolute(pid: u32, seconds: f64) -> bool {
    write(
        pid,
        format!(r#"{{"command":["seek",{seconds:.3},"absolute"],"async":true}}"#) + "\n",
    )
}

/// Load `file` on a standing mpv, replacing what it holds (`loadfile ... "replace"`): the hover
/// resident's per-hover cost is one command instead of a spawn
/// (`src/ui/preview_window/mpv_resident.rs::serve`).
///
/// The launch's per-file options stay in force for every file mpv loads (`--volume`,
/// `--aid=no` at level 0, `--sid=no`/`--sub-auto=no` when subtitles are off; `--start`/`--pause`
/// were omitted for a hover launch; see `src/ui/preview_window/video_launch.rs::mpv_args`). The
/// resident re-sets `volume` and `pause=false` after each load (`serve`).
pub(super) fn load_file(pid: u32, file: &std::path::Path) -> bool {
    write(pid, load_file_line(file))
}

/// `load_file` with an open/retry deadline for the first `loadfile` of a just-spawned resident
/// (`src/ui/preview_window/mpv_resident.rs::PIPE_UP_WAIT` = 120 ms; see `deliver_within`).
pub(super) fn load_file_within(
    pid: u32,
    file: &std::path::Path,
    within: std::time::Duration,
) -> bool {
    write_within(pid, load_file_line(file), within)
}

/// Build `{"command":["loadfile",<json path>,"replace"],"async":true}` plus its trailing newline.
/// Single builder so `load_file` and `load_file_within` send identical bytes.
fn load_file_line(file: &std::path::Path) -> String {
    format!(
        r#"{{"command":["loadfile",{},"replace"],"async":true}}"#,
        a_json_string(&file.to_string_lossy()),
    ) + "\n"
}

/// Send `{"command":["stop"],"async":true}` plus newline: drop the current file and leave mpv
/// idle, not exited. Called when a served hover ends and when a failed serve is left standing by
/// (`src/ui/preview_window/mpv_resident.rs::{finish, serve}`).
pub(super) fn stop_playing(pid: u32) -> bool {
    write(
        pid,
        r#"{"command":["stop"],"async":true}"#.to_string() + "\n",
    )
}

/// Set mpv's `pause` property: `true` holds the current frame, `false` resumes playback.
pub(super) fn set_paused(pid: u32, paused: bool) -> bool {
    write(
        pid,
        format!(r#"{{"command":["set_property","pause",{paused}],"async":true}}"#) + "\n",
    )
}

/// Ask mpv to write a screenshot of its current frame to `file`:
/// `screenshot-to-file <json path> "video"` plus newline.
///
/// `"video"` omits subtitles/OSD. Used by
/// `src/ui/preview_window/pin_bubble.rs::screenshot_of_the_film` (from `grab_bubble_frame`) so a
/// collapsed mpv pin's bubble picture comes from the player's already-decoded frame without
/// spawning `ffmpeg`; the caller polls for the written file.
pub(super) fn screenshot_to_file(pid: u32, file: &std::path::Path) -> bool {
    write(
        pid,
        format!(
            r#"{{"command":["screenshot-to-file",{},"video"],"async":true}}"#,
            a_json_string(&file.to_string_lossy()),
        ) + "\n",
    )
}

/// Ask mpv for its file's duration (UNIT: seconds); `None` if unanswered or unparseable.
///
/// Caller: `src/ui/preview_window/pin_playback.rs::settle_pin_duration`, once per mpv pid on the
/// preview tick when the probe produced no duration; the result is stored in `transport.duration`
/// and the loop length. The bar reads only the stored value
/// (`src/ui/preview_window/pin_playback.rs::pin_duration`), never a pipe. Open retry is
/// `A_DURATION_WAIT` (50 ms), then the reply read is bounded by `READ_WAIT`.
pub(super) fn duration(pid: u32) -> Option<f64> {
    get_property_within(pid, "duration", A_DURATION_WAIT).and_then(|answer| answer.parse().ok())
}

/// Open/retry budget for `duration`'s question, UNIT: ms (50). Used from the preview tick
/// (`src/ui/preview_window/pin_playback.rs::settle_pin_duration`), never inside paint; longer
/// than `READ_WAIT` (10 ms) and shorter than `src/ui/preview_window/mpv_resident.rs::PIPE_UP_WAIT`
/// (120 ms).
const A_DURATION_WAIT: std::time::Duration = std::time::Duration::from_millis(50);

/// Set mpv's `ontop` property: whether the player window stays above other windows.
///
/// WHY: films launch `--ontop` unless drawn into the pin host (`behind_the_host` in
/// `src/ui/preview_window/video_launch.rs::mpv_args`), right for a hover but wrong for a pin
/// without `Pin Mode → Always on Top` (`config.pin_always_on_top`), which must sit behind other
/// programs; a topmost player would cover them and take clicks in the overlap. Both a pin
/// adopting a hover player and a setting change under a running pin send this instead of
/// relaunching (`src/ui/preview_window/video_playback.rs::settle_pinned_mpv_ontop`; also at
/// launch in `src/ui/preview_window/video_playback.rs::start_mpv_video_playback`).
pub(super) fn set_ontop(pid: u32, ontop: bool) -> bool {
    write(
        pid,
        format!(r#"{{"command":["set_property","ontop",{ontop}],"async":true}}"#) + "\n",
    )
}

/// Send `cycle sub`: mpv's own subtitle-track cycle for the pin's `T` key step
/// (`src/ui/preview_window/pin_playback.rs::step_pinned_subtitle`; `src/shell/key_input.rs` maps
/// `VK_T`).
pub(super) fn cycle_subtitles(pid: u32) -> bool {
    write(
        pid,
        r#"{"command":["cycle","sub"],"async":true}"#.to_string() + "\n",
    )
}

/// Add `file` as a subtitle track and select it: `sub-add <json path> "select"` plus newline.
///
/// WHY: a subtitle copy that becomes ready while a pin is up is handed to the running mpv instead
/// of relaunching it — no black frame, no second decode
/// (`src/ui/preview_window/pin_playback.rs::reload_pinned_subtitles` ->
/// `add_the_subtitles_to_the_player`). The copy is a whole subtitle with no streams, so `select`
/// draws it.
pub(super) fn add_subtitles(pid: u32, file: &std::path::Path) -> bool {
    write(
        pid,
        format!(
            r#"{{"command":["sub-add",{},"select"],"async":true}}"#,
            a_json_string(&file.to_string_lossy()),
        ) + "\n",
    )
}

/// Quote `text` as a JSON string argument: escape `\` as `\\` and `"` as `\"`.
///
/// GOTCHA: Windows paths are backslash-heavy; an unescaped `\` or `"` makes mpv reject the JSON
/// line, while a test asserting only the produced string would stay green.
/// Shortcut: no other JSON escapes (no control characters in expected paths).
fn a_json_string(text: &str) -> String {
    format!("\"{}\"", text.replace('\\', "\\\\").replace('"', "\\\""))
}

/// Read-answer budget (`READ_WAIT`, UNIT: 10 ms) and sleep between peeks (`READ_POLL`, UNIT: 1 ms).
///
/// Reads run on the caller's thread — hover freeze
/// (`src/ui/preview_window/pin_playback.rs::freeze_the_hover`), hosted frame checks
/// (`src/ui/preview_window/pin_film_host.rs::the_hosted_frame_is_presented`), resident frame
/// wait (`src/ui/preview_window/mpv_resident.rs::await_the_file`), picture geometry
/// (`src/ui/preview_window/pin_film_thumbnail.rs`), duration on the preview tick
/// (`src/ui/preview_window/pin_playback.rs::settle_pin_duration`) — so a silent player must
/// cost at most this peek loop, never a blocking read (mpv serves one client at a time).
const READ_WAIT: std::time::Duration = std::time::Duration::from_millis(10);
const READ_POLL: std::time::Duration = std::time::Duration::from_millis(1);

/// Max reply bytes copied per peek (UNIT: bytes, 512). mpv replies on one line with short
/// scalars; a line that fills this buffer without `\n` is treated as no reply (see
/// `the_answer_to`).
const REPLY_BYTES: usize = 512;

/// Ask mpv for scalar property `property` as text; `None` on any failure.
///
/// CONTRACT: `None` when no pipe is held, the open fails (only `ERROR_PIPE_BUSY` retried, for
/// `PIPE_OFFER_WAIT * PIPE_OFFERS`), the write fails, the property is unavailable (mpv replies
/// with an error and no `data`, e.g. `time-pos` before a file is loaded), or no complete reply
/// line arrives within `READ_WAIT`. Callers treat `None` as "not known yet".
///
/// Callers: `src/ui/preview_window/pin_playback.rs::freeze_the_hover` (`time-pos`),
/// `src/ui/preview_window/pin_film_host.rs::{the_hosted_frame_is_presented, the_hosted_frame_is_up}`
/// (`time-pos`, `vo-configured`), `src/ui/preview_window/mpv_resident.rs::await_the_file`
/// (`video-params`), `src/ui/preview_window/pin_film_thumbnail.rs::{the_players_picture_size, the_outputs_area}`
/// (`video-params`, `osd-dimensions`).
///
/// `#[cfg(test)]`: unless `WRITE_TO_A_REAL_PIPE`, returns `noted_answer(pid, property)` if a
/// player is held (recording the question in `READ_REQUESTS`).
pub(super) fn get_property(pid: u32, property: &str) -> Option<String> {
    #[cfg(test)]
    if !WRITE_TO_A_REAL_PIPE.load(Ordering::Acquire) {
        return held_player(pid).and_then(|_| noted_answer(pid, property));
    }

    let held = held_player(pid)?;
    // Only busy is retried here: this asks on the thread waiting for the answer, so open patience
    // is the command's 3 offers (`deliver`) rather than `get_property_within`'s caller budget.
    let pipe = open_for_a_question(&held.pipe, PIPE_OFFER_WAIT * PIPE_OFFERS as u32, |error| {
        error.raw_os_error() == Some(ERROR_PIPE_BUSY)
    })?;
    the_answer_to(pipe, property_request(property))
}

/// `get_property` with a caller-chosen open/retry budget `within` for a player that may still be
/// starting (retries `worth_offering_again`); the reply read is still bounded at `READ_WAIT`.
///
/// Callers: `src/ui/preview_window/playback_trace.rs::ask_the_engine` on the playback-trace probe
/// thread (six properties, `AN_ANSWER_WAIT` = 400 ms) and `duration` on the preview tick
/// (`A_DURATION_WAIT` = 50 ms). The trace thread's patience is never paid by the preview loop.
///
/// `#[cfg(test)]`: same noting as `get_property`.
pub(super) fn get_property_within(
    pid: u32,
    property: &str,
    within: std::time::Duration,
) -> Option<String> {
    #[cfg(test)]
    if !WRITE_TO_A_REAL_PIPE.load(Ordering::Acquire) {
        return held_player(pid).and_then(|_| noted_answer(pid, property));
    }

    let held = held_player(pid)?;
    let pipe = open_for_a_question(&held.pipe, within, worth_offering_again)?;
    the_answer_to(pipe, property_request(property))
}

/// Build `{"command":["get_property","<property>"],"request_id":1}` plus newline.
///
/// One builder for production and the real-mpv test helper (`ask_a_real_mpv` filters replies on
/// `"request_id":1`). The trailing newline is required by mpv's JSON IPC.
fn property_request(property: &str) -> String {
    format!(r#"{{"command":["get_property","{property}"],"request_id":1}}"#) + "\n"
}

/// Write `request` on the open pipe and return `reply_data` of the first complete line seen
/// within `READ_WAIT`; `None` on write failure, `PeekNamedPipe` failure, or timeout.
///
/// GOTCHA: replies are peeked, never read. `PeekNamedPipe` copies bytes already available
/// without consuming them and returns immediately when none are, so a silent player costs one
/// `READ_POLL` sleep per peek; a blocking read would hold this thread and mpv's single client
/// slot against every other command. Dropping the pipe discards the reply — no conversation.
fn the_answer_to(mut pipe: std::fs::File, request: String) -> Option<String> {
    use std::io::Write;

    if pipe.write_all(request.as_bytes()).is_err() {
        return None;
    }

    let handle = HANDLE(pipe.as_raw_handle());
    let deadline = std::time::Instant::now() + READ_WAIT;
    let mut landed = [0u8; REPLY_BYTES];
    loop {
        let mut read = 0u32;
        let mut available = 0u32;
        // SAFETY: `handle` wraps `pipe.as_raw_handle()` and `pipe` stays alive for the call;
        // `landed`, `read` and `available` are live locals (`left` is null/optional).
        // PeekNamedPipe copies at most `landed.len()` bytes, writes the copied and available
        // counts, and consumes nothing.
        let peeked = unsafe {
            PeekNamedPipe(
                handle,
                landed.as_mut_ptr().cast(),
                landed.len() as u32,
                &mut read,
                &mut available,
                std::ptr::null_mut(),
            )
        };
        if !peeked.as_bool() {
            return None;
        }

        // A reply is one line; only a newline-terminated line is complete. A partial line is
        // re-peeked next poll (PeekNamedPipe consumes nothing).
        let seen = &landed[..read as usize];
        if let Some(end) = seen.iter().position(|byte| *byte == b'\n') {
            return reply_data(&String::from_utf8_lossy(&seen[..end]));
        }

        if std::time::Instant::now() >= deadline {
            return None;
        }
        std::thread::sleep(READ_POLL);
    }
}

/// Open `\\.\pipe\<name>` read/write, retrying while `worth_it(&error)` and `within` has not
/// expired (sleep `PIPE_OFFER_WAIT`); `None` on a non-retryable error or deadline.
/// `get_property` passes busy-only with a 3 ms budget; `get_property_within` passes
/// `worth_offering_again` with its caller's budget.
fn open_for_a_question(
    name: &str,
    within: std::time::Duration,
    worth_it: fn(&std::io::Error) -> bool,
) -> Option<std::fs::File> {
    let path = format!(r"\\.\pipe\{name}");
    let deadline = std::time::Instant::now() + within;
    loop {
        match std::fs::OpenOptions::new()
            .read(true)
            .write(true)
            .open(&path)
        {
            Ok(pipe) => return Some(pipe),
            Err(error) if worth_it(&error) && std::time::Instant::now() < deadline => {
                std::thread::sleep(PIPE_OFFER_WAIT);
            }
            Err(_) => return None,
        }
    }
}

/// Extract the `"data"` value from one JSON reply line.
///
/// CONTRACT: scalar -> text up to `,` or `}` with surrounding `"` trimmed; missing, empty, or
/// JSON `null` `data` (mpv error reply, e.g. property unavailable) -> `None`; an object value
/// (`video-params`, `osd-dimensions`; see
/// `src/ui/preview_window/pin_film_thumbnail.rs::{the_players_picture_size, the_outputs_area}`)
/// -> the whole balanced `{...}` slice. Unterminated object -> `None`.
///
/// Shortcut: not a JSON parser — a string containing `,` or a brace inside a string breaks it;
/// current property reads are scalars and plain node objects. Upgrade to a parser if such a
/// string is ever read.
fn reply_data(line: &str) -> Option<String> {
    let at = line.find(r#""data""#)? + r#""data""#.len();
    let rest = line[at..].trim_start().strip_prefix(':')?.trim_start();
    if rest.starts_with('{') {
        let mut depth = 0usize;
        for (index, byte) in rest.bytes().enumerate() {
            match byte {
                b'{' => depth += 1,
                b'}' => {
                    depth -= 1;
                    if depth == 0 {
                        return Some(rest[..=index].to_string());
                    }
                }
                _ => {}
            }
        }
        return None;
    }
    let end = rest.find([',', '}']).unwrap_or(rest.len());
    let value = rest[..end].trim();
    (!value.is_empty() && value != "null").then(|| value.trim_matches('"').to_string())
}

/// Test-build log of command lines `deliver`/`deliver_within` would have written, in order.
///
/// Test seam like `spawn_player`'s noted player
/// (`src/ui/preview_window/video_playback.rs::spawn_player`): suite runs open no pipe and start
/// no player. Cleared by `clear_noted`.
#[cfg(test)]
static NOTED: Mutex<Vec<String>> = Mutex::new(Vec::new());

/// Snapshot of the lines in `NOTED`.
#[cfg(test)]
pub(super) fn noted_lines() -> Vec<String> {
    NOTED.lock().map(|noted| noted.clone()).unwrap_or_default()
}

/// Test-build stub answers for property reads: `(pid, property, answer)`. `noted_answer` picks
/// the last matching entry; no entry means silence (`None`), like a player that has not answered.
#[cfg(test)]
static READ_ANSWERS: Mutex<Vec<(u32, String, Option<String>)>> = Mutex::new(Vec::new());

/// Test-build log of property questions asked, as `"<pid>:<property>"` in order.
#[cfg(test)]
static READ_REQUESTS: Mutex<Vec<String>> = Mutex::new(Vec::new());

/// Push a stub answer for `(pid, property)` in a test build; the last match wins.
#[cfg(test)]
pub(super) fn answer_a_read(pid: u32, property: &str, answer: Option<&str>) {
    if let Ok(mut answers) = READ_ANSWERS.lock() {
        answers.push((pid, property.to_string(), answer.map(str::to_string)));
    }
}

/// Snapshot of `READ_REQUESTS`.
#[cfg(test)]
pub(super) fn noted_reads() -> Vec<String> {
    READ_REQUESTS
        .lock()
        .map(|asked| asked.clone())
        .unwrap_or_default()
}

/// Clear stub answers and recorded questions (test isolation).
#[cfg(test)]
pub(super) fn clear_reads() {
    if let Ok(mut answers) = READ_ANSWERS.lock() {
        answers.clear();
    }
    if let Ok(mut asked) = READ_REQUESTS.lock() {
        asked.clear();
    }
}

/// Test-build read: record `"<pid>:<property>"` in `READ_REQUESTS`, then return the last matching
/// answer in `READ_ANSWERS`, or `None`.
#[cfg(test)]
fn noted_answer(pid: u32, property: &str) -> Option<String> {
    if let Ok(mut asked) = READ_REQUESTS.lock() {
        asked.push(format!("{pid}:{property}"));
    }
    READ_ANSWERS.lock().ok().and_then(|answers| {
        answers
            .iter()
            .rev()
            .find(|(owner, name, _)| *owner == pid && name == property)
            .and_then(|(_, _, answer)| answer.clone())
    })
}

/// Clear the test-build command log (`NOTED`).
#[cfg(test)]
pub(super) fn clear_noted() {
    if let Ok(mut noted) = NOTED.lock() {
        noted.clear();
    }
}

#[cfg(test)]
mod tests {
    use super::super::tests::the_room_to_itself;
    use super::*;

    /// Consecutive `next_pipe_name` calls differ, so two launches cannot share a pipe.
    #[test]
    fn the_pipe_a_launch_names_is_never_one_another_launch_named() {
        assert_ne!(
            next_pipe_name(),
            next_pipe_name(),
            "two launches must never be told the same pipe, or a command aimed at one player \
             reaches whichever process happened to open that name first"
        );
    }

    /// Commands go only to the pid currently held in `CURRENT_PIPE`: a forgotten or unknown pid
    /// gets `false` and writes nothing.
    #[test]
    fn a_command_reaches_the_player_it_names_and_no_other() {
        let _room = the_room_to_itself();

        clear_noted();
        remember_pipe(41, "a-pipe", false);

        assert!(
            set_volume(41, 40),
            "the player this app holds is the one a command goes to"
        );
        assert_eq!(
            noted_lines(),
            vec![format!(
                "{}\n",
                r#"{"command":["set_property","volume",40],"async":true}"#
            )],
            "the volume is set on the player's own property, and the line wants no answer — one \
             line, because a player a level above nothing was begun at has its audio already"
        );

        assert!(
            !set_volume(43, 40),
            "a pid this app holds no pipe for is nobody's player, so nothing is written"
        );
        assert_eq!(noted_lines().len(), 1, "and nothing is written for it");

        forget_pipe(41);
        forget_pipe(43);
        clear_noted();
    }

    /// A level above 0 on a launch with `--aid=no` (`audio_off = true`) writes `volume` then
    /// `aid=auto` once; level 0 writes only `volume`; later levels skip the track ask.
    ///
    /// ORDER: the level line precedes the track ask so audio opens at the requested level, not
    /// mpv's default; `audio_off` clears only after the ask lands.
    #[test]
    fn a_level_moved_above_nothing_on_a_player_begun_without_audio_asks_for_the_track_once() {
        // `NOTED` is shared with other pin tests; `the_room_to_itself` (the pin test mutex,
        // `src/ui/preview_window/pin_window.rs::PIN_TESTS_ONE_AT_A_TIME`) serialises the three tests here that read or
        // clear it, so no sibling clears between the lines counted below.
        let _room = the_room_to_itself();

        clear_noted();
        // Launch shape at volume 0: no audio track selected (`--aid=no`).
        remember_pipe(31, "a-muted-launch-pipe", true);

        // Level 0: volume only; no track asked back.
        assert!(set_volume(31, 0));
        assert_eq!(
            noted_lines(),
            vec![format!(
                "{}\n",
                r#"{"command":["set_property","volume",0],"async":true}"#
            )],
            "the level alone, because nothing is heard at it and no track is asked back"
        );
        clear_noted();

        // First level above 0: volume first, then `aid=auto`, in that order.
        assert!(set_volume(31, 40));
        assert_eq!(
            noted_lines(),
            vec![
                format!(
                    "{}\n",
                    r#"{"command":["set_property","volume",40],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","aid","auto"],"async":true}"#
                ),
            ],
            "the level first, and then `aid` set back to `auto` — the selection a launch with \
             audio leaves the property at"
        );

        // `audio_off` has cleared: later drag steps send volume only.
        assert!(set_volume(31, 55));
        assert_eq!(
            noted_lines().len(),
            3,
            "the track is asked for once per player, and not once per step of a drag"
        );

        forget_pipe(31);
        clear_noted();
    }

    /// Wire format of the seek, pause, ontop, mute, subtitle-cycle and sub-add commands: one
    /// newline-terminated JSON line each, `"async":true`, and Windows paths JSON-escaped.
    #[test]
    fn each_command_is_the_line_mpv_is_told_with() {
        let _room = the_room_to_itself();

        clear_noted();
        remember_pipe(7, "a-pipe", false);

        assert!(seek_absolute(7, 90.0));
        assert!(set_paused(7, true));
        assert!(set_paused(7, false));
        assert!(set_ontop(7, false));
        assert!(set_muted(7, false));
        assert!(set_muted(7, true));
        assert!(cycle_subtitles(7));
        assert!(add_subtitles(
            7,
            std::path::Path::new(r"films\an episode.srt")
        ));

        assert_eq!(
            noted_lines(),
            vec![
                format!(
                    "{}\n",
                    r#"{"command":["seek",90.000,"absolute"],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","pause",true],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","pause",false],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","ontop",false],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","mute",false],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","mute",true],"async":true}"#
                ),
                format!("{}\n", r#"{"command":["cycle","sub"],"async":true}"#),
                format!(
                    "{}\n",
                    r#"{"command":["sub-add","films\\an episode.srt","select"],"async":true}"#
                ),
            ],
            "each line names the command and its argument, and every one is async — and a \
             Windows path is escaped, because a backslash is what JSON reads a string's escape by"
        );

        forget_pipe(7);
        clear_noted();
    }

    /// Test seam for reads (`noted_answer`): a held pid gets its stubbed answer, an unstubbed
    /// property or unheld pid returns `None`, and `READ_REQUESTS` logs only the held pid's asks.
    #[test]
    fn a_property_is_read_back_from_the_player_that_is_held() {
        let _room = the_room_to_itself();

        clear_reads();
        remember_pipe(51, "a-pipe", false);
        answer_a_read(51, "time-pos", Some("12.345000"));

        assert_eq!(
            get_property(51, "time-pos").as_deref(),
            Some("12.345000"),
            "the second the player is standing at is read back as the player spelled it"
        );
        assert_eq!(
            get_property(51, "vo-configured"),
            None,
            "a property nothing answered for is a player that has not said, which is not a value"
        );
        assert_eq!(
            get_property(53, "time-pos"),
            None,
            "a pid this app holds no pipe for is nobody's player, so nothing is asked of it"
        );
        assert_eq!(
            noted_reads(),
            vec!["51:time-pos".to_string(), "51:vo-configured".to_string()],
            "and the question that was asked is the one the caller named, of the player it named"
        );

        forget_pipe(51);
        clear_reads();
    }

    /// `reply_data` extracts the `"data"` value: number/bool scalar, `None` for missing data or
    /// `null`, whole `{...}` object for a node property, `None` for an unterminated object.
    #[test]
    fn the_value_is_the_one_after_data_and_an_unavailable_property_has_none() {
        assert_eq!(
            reply_data(r#"{"error":"success","data":12.345,"request_id":1}"#).as_deref(),
            Some("12.345"),
            "a number is the text after `data` up to the field beside it"
        );
        assert_eq!(
            reply_data(r#"{"error":"success","data":true,"request_id":2}"#).as_deref(),
            Some("true"),
            "and a boolean is the word mpv spells it with"
        );
        assert_eq!(
            reply_data(r#"{"error":"property unavailable","request_id":3}"#),
            None,
            "a property with no value is answered with an error and no data, which is no answer"
        );
        assert_eq!(
            reply_data(r#"{"error":"success","data":null,"request_id":4}"#),
            None,
            "and a null is a value of nothing, which is the same answer here"
        );
        // Node-property reply (`osd-dimensions` shape;
        // `src/ui/preview_window/pin_film_thumbnail.rs::the_outputs_area` reads this kind of
        // value): must come back whole, not cut at the first comma.
        assert_eq!(
            reply_data(
                r#"{"data":{"w":640,"h":300,"par":1.000000,"aspect":2.133333,"mt":0,"mb":0,"ml":53,"mr":54},"request_id":5,"error":"success"}"#
            )
            .as_deref(),
            Some(r#"{"w":640,"h":300,"par":1.000000,"aspect":2.133333,"mt":0,"mb":0,"ml":53,"mr":54}"#),
            "an object is handed back to the brace that closes it, and the braces inside it with it"
        );
        assert_eq!(
            reply_data(r#"{"data":{"w":640,"h":300"#),
            None,
            "and an object that never closes is not an answer"
        );
    }

    /// End-to-end: write one `quit` line to a real installed mpv's IPC pipe and verify the
    /// process exits. `#[ignore]`: starts a real mpv (`src/formats/codecs.rs::resolve_mpv`),
    /// which the normal suite must never do (see `write_to_a_real_pipe`). Run alone:
    /// `cargo test a_real_mpv_quits_on_the_line_this_app_writes -- --ignored`.
    ///
    /// WHY: other tests assert only the strings built here; a missing trailing newline was
    /// invisible to them while mpv ignored the line. `quit` is observable without a film or reply.
    #[test]
    #[ignore = "starts a real mpv, which a test run must never do; needs one installed"]
    fn a_real_mpv_quits_on_the_line_this_app_writes() {
        use crate::app::engine_processes;
        use crate::formats::codecs;
        use std::process::Stdio;
        use std::time::{Duration, Instant};

        let Some(program) = codecs::resolve_mpv(None, &codecs::mpv_installs()) else {
            println!("this machine has no mpv, so there is no pipe to hand a line to");
            return;
        };

        // The app's own pipe name generator and IPC argument shape.
        let name = next_pipe_name();
        let ipc = format!(r#"--input-ipc-server=\\.\pipe\{name}"#);

        // Headless and idle like the app's own launches (`--no-config`,
        // `src/ui/preview_window/video_launch.rs::mpv_args`), plus no audio/video output and no
        // console (`src/app/engine_processes.rs::hidden_command`).
        let started = engine_processes::hidden_command(&program)
            .args([
                "--no-config",
                "--idle=yes",
                "--vo=null",
                "--ao=null",
                ipc.as_str(),
            ])
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn();

        let mut player = match started {
            Ok(player) => player,
            Err(error) => {
                println!(
                    "mpv is installed but could not be started ({}), so there is no pipe to hand \
                     a line to",
                    error.kind()
                );
                return;
            }
        };

        remember_pipe(player.id(), &name, false);
        write_to_a_real_pipe(true);

        // The pipe appears after spawn; retry the handover until the line lands.
        let quit = r#"{"command":["quit"]}"#.to_string() + "\n";
        let patience = Instant::now() + Duration::from_secs(5);
        let look = Duration::from_millis(25);
        let mut handed = false;
        while !handed && Instant::now() < patience {
            handed = write(player.id(), quit.clone());
            if !handed {
                std::thread::sleep(look);
            }
        }

        // Assertion this test exists for: mpv must exit after reading the line. A line mpv cannot
        // read (e.g. missing newline) leaves the player running, which string tests never caught.
        let gone_by = Instant::now() + Duration::from_secs(5);
        let mut gone = false;
        while !gone && Instant::now() < gone_by {
            gone = matches!(player.try_wait(), Ok(Some(_)));
            if !gone {
                std::thread::sleep(look);
            }
        }

        if !gone {
            let _ = player.kill();
        }
        let _ = player.wait();
        forget_pipe(player.id());
        write_to_a_real_pipe(false);

        assert!(
            handed,
            "the line has to reach the player's pipe: a pipe that cannot be opened is not a player \
             this app can tell anything, and the one just started is up"
        );
        assert!(
            gone,
            "mpv has to quit on the line this app writes it, and a player still up five seconds \
             later is a line mpv never read — which is what a command line without the newline the \
             JSON IPC delimits on is, however exactly the string of it is asserted"
        );
    }

    /// A back-to-back `seek_absolute` + `set_paused` pair sent 60 times must all be accepted by a
    /// real mpv. `#[ignore]`, alone, same requirements as the real-mpv test above.
    ///
    /// WHY: this pair is the loop rewind (`src/ui/preview_window/video_hw.rs::video_loop_tick`);
    /// mpv serves one client at a time and frees the pipe instance shortly after close, so the
    /// second line can be refused with `ERROR_PIPE_BUSY` without `deliver`'s retry (see
    /// `PIPE_OFFER_WAIT`).
    #[test]
    #[ignore = "starts a real mpv, which a test run must never do; needs one installed"]
    fn a_real_mpv_takes_every_line_of_a_pair_written_back_to_back() {
        use crate::app::engine_processes;
        use crate::formats::codecs;
        use std::process::Stdio;
        use std::time::{Duration, Instant};

        let Some(program) = codecs::resolve_mpv(None, &codecs::mpv_installs()) else {
            println!("this machine has no mpv, so there is no pipe to hand a pair to");
            return;
        };

        let name = next_pipe_name();
        let ipc = format!(r#"--input-ipc-server=\\.\pipe\{name}"#);
        let started = engine_processes::hidden_command(&program)
            .args([
                "--no-config",
                "--idle=yes",
                "--vo=null",
                "--ao=null",
                ipc.as_str(),
            ])
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn();

        let mut player = match started {
            Ok(player) => player,
            Err(error) => {
                println!(
                    "mpv is installed but could not be started ({}), so there is no pipe to hand \
                     a pair to",
                    error.kind()
                );
                return;
            }
        };

        remember_pipe(player.id(), &name, false);
        write_to_a_real_pipe(true);

        // Wait for the first line to land (pipe appears after spawn). An idle player has no film
        // for a seek to move and ignores the command; the test targets pipe acceptance under a
        // pair, not mpv's handling of either line.
        let patience = Instant::now() + Duration::from_secs(5);
        let look = Duration::from_millis(25);
        let mut handed = false;
        while !handed && Instant::now() < patience {
            handed = seek_absolute(player.id(), 0.0);
            if !handed {
                std::thread::sleep(look);
            }
        }
        assert!(
            handed,
            "the first line has to reach the player's pipe: a pipe that cannot be opened is not a \
             player this app can tell anything"
        );

        let mut refused = 0;
        for _ in 0..60 {
            if !seek_absolute(player.id(), 0.0) || !set_paused(player.id(), true) {
                refused += 1;
            }
        }

        let _ = player.kill();
        let _ = player.wait();
        forget_pipe(player.id());
        write_to_a_real_pipe(false);

        assert_eq!(
            refused, 0,
            "every line of every pair has to be accepted: a pipe with both hands full is waited \
             out, because a line answered false is a command the film on screen never hears"
        );
    }

    /// End-to-end: a real mpv launched by `src/ui/preview_window/video_launch.rs::mpv_args` at
    /// volume 0 (`--aid=no`) must select a track and play at 40 after `set_volume(pid, 40)`.
    /// `#[ignore]`, alone.
    ///
    /// Fixture: writes a 16x16 24-bit BMP and a 1 s mono 8 kHz 16-bit PCM WAV into a temp dir and
    /// hands the WAV to mpv via `--audio-file`, with `--image-display-duration=inf`, `--vo=null`,
    /// `--ao=null`. WHY two files: a WAV alone with `--aid=no` exits 2 before its pipe exists
    /// (measured), while an mpv film always has a picture keeping the player alive.
    ///
    /// Reads (`aid`, `audio-codec-name`, `volume`) use `ask_a_real_mpv`, one short connection per
    /// question: mpv serves one client at a time, so a connection held open would make
    /// `set_volume`'s `deliver` retry and give up. The answer poll (see `the_level_was_taken`)
    /// loops because the write landing and mpv reading it are two moments.
    #[test]
    #[ignore = "starts a real mpv, which a test run must never do; needs one installed"]
    fn a_real_mpv_begun_without_audio_takes_the_track_back() {
        use super::super::video_launch;
        use crate::app::engine_processes;
        use crate::formats::codecs;
        use std::process::Stdio;
        use std::time::{Duration, Instant};

        let Some(program) = codecs::resolve_mpv(None, &codecs::mpv_installs()) else {
            println!("this machine has no mpv, so there is no player to ask for the track back");
            return;
        };

        let folder = std::env::temp_dir().join("rust-hover-preview-mpv-aid-test");
        let picture = folder.join("a-picture.bmp");
        let soundtrack = folder.join("a-second-of-silence.wav");
        if std::fs::create_dir_all(&folder).is_err()
            || write_a_picture(&picture).is_err()
            || write_a_second_of_silence(&soundtrack).is_err()
        {
            println!(
                "the temp folder or the test's two files cannot be written, so there is no \
                      film to begin"
            );
            let _ = std::fs::remove_dir_all(&folder);
            return;
        }

        // The app's launch shape for a film at 0%: `mpv_args` yields `--aid=no` at volume 0, and
        // the pipe name comes from `next_pipe_name`.
        let name = next_pipe_name();
        let args = video_launch::mpv_args(
            &picture, 0, 0, 320, 240, 0.0, false, 0, None, false, false, None, &name, false, true,
            false,
        );
        let audio_file = format!("--audio-file={}", soundtrack.to_string_lossy());
        let started = engine_processes::hidden_command(&program)
            .args(&args)
            .args([
                audio_file.as_str(),
                "--image-display-duration=inf",
                "--vo=null",
                "--ao=null",
            ])
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn();

        let mut player = match started {
            Ok(player) => player,
            Err(error) => {
                println!(
                    "mpv is installed but could not be started ({}), so there is no player to ask \
                     for the track back",
                    error.kind()
                );
                let _ = std::fs::remove_dir_all(&folder);
                return;
            }
        };

        let look = Duration::from_millis(25);
        remember_pipe(
            player.id(),
            &name,
            video_launch::mpv_launched_without_audio(0),
        );
        write_to_a_real_pipe(true);

        // Wait until mpv lists both tracks (picture + `--audio-file`): a pipe not listening yet
        // answers nothing, and a film still opening lists fewer than the two it was given.
        let patience = Instant::now() + Duration::from_secs(15);
        let mut tracks = String::new();
        while Instant::now() < patience {
            tracks = ask_a_real_mpv(&name, "track-list/count").unwrap_or_default();
            if data_of(&tracks).and_then(|count| count.parse::<u32>().ok()) == Some(2) {
                break;
            }
            std::thread::sleep(look);
        }
        let loaded = data_of(&tracks).and_then(|count| count.parse::<u32>().ok()) == Some(2);

        // The production pair with production state (`remember_pipe` recorded `audio_off` =
        // `mpv_launched_without_audio(0)`); retry while the pipe settles after the last client.
        let mut told = false;
        if loaded {
            let by = Instant::now() + Duration::from_secs(5);
            told = set_volume(player.id(), 40);
            while !told && Instant::now() < by {
                std::thread::sleep(look);
                told = set_volume(player.id(), 40);
            }
        }

        // mpv's own answers, asked on the same pipe: selected track (`aid`), its codec
        // (`audio-codec-name`), and level (`volume`). A player that heard only the volume has no
        // audio codec/selected track — the silent-film fault this pair fixes — so assertions use
        // mpv's answers, not the line this app wrote. Poll until `the_level_was_taken` (or
        // timeout) because a read between the volume line and the track ask sees the old state.
        let by = Instant::now() + Duration::from_secs(5);
        let (mut aid, mut codec, mut volume) = (String::new(), String::new(), String::new());
        while loaded && Instant::now() < by {
            aid = ask_a_real_mpv(&name, "aid").unwrap_or_default();
            codec = ask_a_real_mpv(&name, "audio-codec-name").unwrap_or_default();
            volume = ask_a_real_mpv(&name, "volume").unwrap_or_default();
            if the_level_was_taken(&aid, &codec, &volume) {
                break;
            }
            std::thread::sleep(look);
        }

        let _ = player.kill();
        let _ = player.wait();
        forget_pipe(player.id());
        write_to_a_real_pipe(false);
        let _ = std::fs::remove_dir_all(&folder);

        assert!(
            loaded,
            "the player has to open the film the test wrote, which is a picture and a soundtrack \
             and nothing else: it listed \"{tracks}\" tracks, and a player that never had the film \
             cannot be asked what its soundtrack became"
        );
        assert!(
            told,
            "the level has to reach the player's pipe, or there is no pair under test at all"
        );
        assert!(
            data_of(&aid)
                .and_then(|id| id.parse::<i64>().ok())
                .is_some_and(|id| id > 0),
            "the track has to be selected back on the player, which is what the second half of the \
             pair is for: `aid` answered \"{aid}\" after a level above nothing on a player the launch \
             gave no audio at all"
        );
        assert!(
            !data_of(&codec).unwrap_or_default().is_empty(),
            "and the track has to be one the player can decode, which is what a level is heard \
             through: `audio-codec-name` answered \"{codec}\""
        );
        assert!(
            data_of(&volume)
                .and_then(|level| level.parse::<f64>().ok())
                .is_some_and(|level| (level - 40.0).abs() < 0.01),
            "and the level has to be the one the knob was moved to: `volume` answered \"{volume}\""
        );
    }

    /// Write a 16x16 uncompressed 24-bit BMP (54-byte header + 16*16*3 pixel bytes at 0x60). Its
    /// only role in the test above is a picture track keeping mpv alive while audio is asked for.
    fn write_a_picture(path: &std::path::Path) -> std::io::Result<()> {
        let side = 16u32;
        let pixels = side * side * 3;
        let mut bmp = Vec::with_capacity(54 + pixels as usize);
        bmp.extend_from_slice(b"BM");
        bmp.extend_from_slice(&(54 + pixels).to_le_bytes());
        bmp.extend_from_slice(&0u16.to_le_bytes());
        bmp.extend_from_slice(&0u16.to_le_bytes());
        bmp.extend_from_slice(&54u32.to_le_bytes());
        bmp.extend_from_slice(&40u32.to_le_bytes());
        bmp.extend_from_slice(&(side as i32).to_le_bytes());
        bmp.extend_from_slice(&(side as i32).to_le_bytes());
        bmp.extend_from_slice(&1u16.to_le_bytes());
        bmp.extend_from_slice(&24u16.to_le_bytes());
        bmp.extend_from_slice(&0u32.to_le_bytes());
        bmp.extend_from_slice(&pixels.to_le_bytes());
        bmp.extend_from_slice(&2835i32.to_le_bytes());
        bmp.extend_from_slice(&2835i32.to_le_bytes());
        bmp.extend_from_slice(&0u32.to_le_bytes());
        bmp.extend_from_slice(&0u32.to_le_bytes());
        bmp.resize(54 + pixels as usize, 0x60);
        std::fs::write(path, bmp)
    }

    /// Write a 1 s mono 8 kHz 16-bit PCM WAV (44-byte header + 16000 zero bytes): the audio track
    /// the test above attaches with `--audio-file`.
    fn write_a_second_of_silence(path: &std::path::Path) -> std::io::Result<()> {
        let samples = 8000u32;
        let data = samples * 2;
        let mut wav = Vec::with_capacity(44 + data as usize);
        wav.extend_from_slice(b"RIFF");
        wav.extend_from_slice(&(36 + data).to_le_bytes());
        wav.extend_from_slice(b"WAVEfmt ");
        wav.extend_from_slice(&16u32.to_le_bytes());
        wav.extend_from_slice(&1u16.to_le_bytes());
        wav.extend_from_slice(&1u16.to_le_bytes());
        wav.extend_from_slice(&8000u32.to_le_bytes());
        wav.extend_from_slice(&16000u32.to_le_bytes());
        wav.extend_from_slice(&2u16.to_le_bytes());
        wav.extend_from_slice(&16u16.to_le_bytes());
        wav.extend_from_slice(b"data");
        wav.extend_from_slice(&data.to_le_bytes());
        wav.resize(44 + data as usize, 0);
        std::fs::write(path, wav)
    }

    /// Poll predicate for the real-mpv test: `aid` parses to a track id > 0, `audio-codec-name`
    /// has non-empty data, and `volume` is 40 ± 0.01. Final assertions decide the result.
    fn the_level_was_taken(aid: &str, codec: &str, volume: &str) -> bool {
        data_of(aid)
            .and_then(|id| id.parse::<i64>().ok())
            .is_some_and(|id| id > 0)
            && !data_of(codec).unwrap_or_default().is_empty()
            && data_of(volume)
                .and_then(|level| level.parse::<f64>().ok())
                .is_some_and(|level| (level - 40.0).abs() < 0.01)
    }

    /// Ask a real mpv `property` on its own connection: open with busy retries, write
    /// `property_request`, read lines until one contains `"request_id":1` (max 4), and close the
    /// pipe before returning (mpv serves one client at a time; a held connection blocks
    /// `set_volume`'s `deliver`). The caller waits at most 10 s (`recv_timeout`); a stalled reader
    /// thread exits when the player closes its pipe.
    ///
    /// CONTRACT: `None` on open failure, write failure, EOF, no matching reply within 4 lines, or
    /// timeout. A refused request still carries `"request_id":1` with no `data`, which `data_of`
    /// turns into `None`.
    fn ask_a_real_mpv(name: &str, property: &str) -> Option<String> {
        use std::io::{BufRead, Write};

        let path = format!(r"\\.\pipe\{name}");
        // Build the request before spawning: the thread then owns only its `String` line and
        // pipe, with nothing borrowed outliving the call. Same builder as production
        // (`property_request`).
        let line = property_request(property);
        let (send, receive) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let answer = (|| -> Option<String> {
                let mut offers = PIPE_OFFERS;
                let mut pipe = loop {
                    offers -= 1;
                    match std::fs::OpenOptions::new()
                        .read(true)
                        .write(true)
                        .open(&path)
                    {
                        Ok(pipe) => break pipe,
                        Err(error)
                            if offers > 0 && error.raw_os_error() == Some(ERROR_PIPE_BUSY) =>
                        {
                            std::thread::sleep(PIPE_OFFER_WAIT);
                        }
                        Err(_) => return None,
                    }
                };
                pipe.write_all(line.as_bytes()).ok()?;

                // A fresh connection observes no properties, so the reply is normally the first
                // line; up to 4 lines are scanned and matched by `"request_id":1` (from
                // `property_request`) rather than relying on order.
                let mut reader = std::io::BufReader::new(pipe);
                let mut answer_line = String::new();
                for _ in 0..4 {
                    answer_line.clear();
                    if reader.read_line(&mut answer_line).ok()? == 0 {
                        return None;
                    }
                    if answer_line.contains("\"request_id\":1") {
                        return Some(answer_line);
                    }
                }
                None
            })();
            let _ = send.send(answer);
        });

        receive
            .recv_timeout(std::time::Duration::from_secs(10))
            .ok()
            .flatten()
    }

    /// Test-side `data` extractor: text after `"data":`, strings unquoted, scalars cut at `,`/`}`;
    /// `None` when no `data` (mpv error reply). Unlike `reply_data`, `"data":null` yields
    /// `Some("null")`; only the ignored tests call this.
    fn data_of(answer: &str) -> Option<String> {
        let data = answer.split("\"data\":").nth(1)?.trim_start();
        match data.strip_prefix('"') {
            Some(text) => Some(text.split('"').next()?.to_string()),
            None => Some(data.split([',', '}']).next()?.trim().to_string()),
        }
    }

    /// End-to-end read: `get_property` over a real mpv pipe. An idle player is asked
    /// `idle-active` (expects `"true"`) and `time-pos` (expects `None` until a file is loaded —
    /// the same not-yet state the handover waits past:
    /// `src/ui/preview_window/pin_film_host.rs::the_hosted_frame_is_presented`). `#[ignore]`, alone.
    #[test]
    #[ignore = "starts a real mpv, which a test run must never do; needs one installed"]
    fn a_real_mpv_answers_the_property_this_app_asks_it() {
        use crate::app::engine_processes;
        use crate::formats::codecs;
        use std::process::Stdio;
        use std::time::{Duration, Instant};

        let Some(program) = codecs::resolve_mpv(None, &codecs::mpv_installs()) else {
            println!("this machine has no mpv, so there is no pipe to ask anything of");
            return;
        };

        let name = next_pipe_name();
        let ipc = format!(r#"--input-ipc-server=\\.\pipe\{name}"#);
        let started = engine_processes::hidden_command(&program)
            .args([
                "--no-config",
                "--idle=yes",
                "--vo=null",
                "--ao=null",
                ipc.as_str(),
            ])
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn();

        let mut player = match started {
            Ok(player) => player,
            Err(error) => {
                println!(
                    "mpv is installed but could not be started ({}), so there is no pipe to ask \
                     anything of",
                    error.kind()
                );
                return;
            }
        };

        remember_pipe(player.id(), &name, false);
        write_to_a_real_pipe(true);

        // The pipe appears after spawn; poll until `get_property` returns an answer.
        let patience = Instant::now() + Duration::from_secs(5);
        let look = Duration::from_millis(25);
        let mut idle = None;
        while idle.is_none() && Instant::now() < patience {
            idle = get_property(player.id(), "idle-active");
            if idle.is_none() {
                std::thread::sleep(look);
            }
        }

        // Unloaded property: mpv error reply with no data -> `None`.
        let unloaded = get_property(player.id(), "time-pos");

        let _ = player.kill();
        let _ = player.wait();
        forget_pipe(player.id());
        write_to_a_real_pipe(false);

        assert_eq!(
            idle.as_deref(),
            Some("true"),
            "an idle player answers the question this app asks it, out of the line this app reads: \
             {:?}",
            idle
        );
        assert_eq!(
            unloaded, None,
            "and a property it has no value for is no answer rather than a value of nothing: \
             {unloaded:?}"
        );
    }
}
