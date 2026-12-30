//! `RHP_PLAYBACK_TRACE` log for a film that plays with no sound: launch level/form, mpv's six audio
//! answers and verdict, both players' own stream lines, kill confirmation, and Windows mixer
//! session lines (`audio_session`). Writes `%TEMP%\rhp-playback-trace.log`.
//!
//! GATE: `asked()` (once-cached presence of `RHP_PLAYBACK_TRACE`); unset in a non-test build means
//! no line formatted, no thread spawned, no pipe opened. `wanted()` is `asked() || cfg!(test)`.
//! The log is this process's own: its first line truncates the file (`STARTED`), later lines
//! append + flush — unlike `src/ui/preview_window/pin_trace.rs::write`, which only appends.
//!
//! The four roads to a silent film (`Verdict`):
//!
//! - `NoTrack`: launch gave mpv no track (`--aid=no` at level 0, `video_launch::AudioForm::NoTrack`),
//!   so Windows never sees a session; `aid == "no"`.
//! - `NoDevice`: track selected but no real output opened (`an_output_opened`: `current-ao` named,
//!   non-empty, != `null`, and `audio-out-params` present). mpv logs the refusal
//!   (`Could not open/initialize audio device -> no sound`, drained by `player_logs`); ffplay
//!   writes its own failure to stderr.
//! - `Silent`: track + open output + player told to be quiet (`volume <= 0.0` or `mute == true`)
//!   while the launch asked a level (`!video_launch::mpv_launched_without_audio(asked)`);
//!   `asked 100 volume 0 mute no`. Unknown `volume`/`mute` is not silence.
//! - `SessionMuted`: player answers `Heard` but its Windows session is muted (`mixer 1.000 mute
//!   yes` under `volume 94 mute no`; captured run 2 of 18 players). Never returned by
//!   `EngineAnswers::verdict`: `audio_session::look_and_cure` cures the session and
//!   `audio_session::Seen::the_verdict_of` folds the verdict in.
//!
//! Discriminator (`EngineAnswers::verdict`): `aid` (`"no"` => `NoTrack`; missing => `Unanswered`),
//! then `an_output_opened` (`NoDevice`), then `told_to_be_quiet` (`Silent`), else `Heard`.
//!
//! GOTCHA: ask `current-ao` (driver in use), never `ao` (option; never set by
//! `video_launch::mpv_args` and answers `[]`, not the empty string). `null` is mpv's fallback, makes
//! no session, and still reports `audio-out-params`.
//!
//! THREADING: the six mpv properties are read on the spawned `playback-engine` thread
//! (`watch_the_engine`), never the preview loop; the guard's `spawn_probe` thread reads them the
//! same way. mpv's pipe appears 40-211 ms after spawn (`mpv_ipc` notes), so each property open is
//! bounded by `AN_ANSWER_WAIT` via `mpv_ipc::get_property_within` (also called by
//! `mpv_ipc::duration` on the preview tick with a 50 ms budget). Session lines run on
//! `audio_session::watch_the_mixer`'s `playback-mixer` thread (mpv via `watch_the_engine`; ffplay
//! directly from `video_playback.rs`).

use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Once;
use std::time::Duration;

use super::video_launch::{AudioForm, Engine};
use super::MediaType;

static READ: Once = Once::new();
static ASKED: AtomicBool = AtomicBool::new(false);

/// Whether `RHP_PLAYBACK_TRACE` is set (`var_os().is_some()`; presence is enough).
///
/// INVARIANT: read once through `Once` and cached in `ASKED`; later env changes are not seen.
pub(super) fn asked() -> bool {
    READ.call_once(|| {
        ASKED.store(
            std::env::var_os("RHP_PLAYBACK_TRACE").is_some(),
            Ordering::Relaxed,
        );
    });
    ASKED.load(Ordering::Relaxed)
}

/// Whether a trace line can go anywhere: `asked()` or a test build's `NOTED` seam.
///
/// Callers check this before formatting trace-only inserts (`video_playback.rs` kill line), so an
/// untraced non-test run pays one atomic load. The macro itself checks only `asked()`.
pub(super) fn wanted() -> bool {
    asked() || cfg!(test)
}

/// Path a run writes its lines to: `%TEMP%\rhp-playback-trace.log` (`std::env::temp_dir()`).
fn the_log_file() -> PathBuf {
    std::env::temp_dir().join("rhp-playback-trace.log")
}

/// Latch for "this process has created its log": `write_to` truncates the file once under it, and
/// every later line appends. `Once` makes the first-line truncation race-free across threads.
static STARTED: Once = Once::new();

/// Write one `{stamp} {line}` record to `%TEMP%\rhp-playback-trace.log` and flush it.
///
/// CONTRACT: the first line of this process truncates the file afresh; later lines append (see
/// `STARTED`). WHY: a run's log must hold only that run's lines. Unlike
/// `src/ui/preview_window/pin_trace.rs::write`, which appends only; do not assume truncation there.
/// Write/flush errors are ignored; the file is created if missing.
pub(super) fn write(line: &str) {
    write_to(&the_log_file(), &STARTED, line);
}

/// `write` with the path and run latch injected so a test can exercise a fresh start in-process
/// (see `STARTED`; `a_run_keeps_its_own_lines_and_a_fresh_start_makes_the_file_over`).
/// UNIT: stamp = UNIX epoch seconds + 3-digit millis (`-` if the clock predates the epoch).
fn write_to(path: &Path, started: &Once, line: &str) {
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|elapsed| format!("{}.{:03}", elapsed.as_secs(), elapsed.subsec_millis()))
        .unwrap_or_else(|_| "-".to_string());
    // ORDER: truncate once under the latch before any append; `call_once` blocks other threads
    // until the create finishes, so only the first line of the process truncates.
    started.call_once(|| {
        let _ = std::fs::File::create(path);
    });
    if let Ok(mut file) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path)
    {
        use std::io::Write;
        let _ = writeln!(file, "{stamp} {line}");
        let _ = file.flush();
    }
}

/// Record one line a player wrote on its own stream (`stream` = `"mpv log"` or `"ffplay stderr"`),
/// tagged with `pid`; no-op unless `asked()`.
///
/// WHY: only the player can report a device that would not open; mpv writes its log on stdout and
/// ffplay its errors on stderr, both drained by `player_logs` (`drain_a_player_log`,
/// `drain_a_players_errors`). GOTCHA: ffplay stderr is also piped for guard-only untraced launches;
/// those lines are dropped here (`!asked()`) and consumed by `audio_guard::a_players_line` instead.
pub(super) fn a_players_line(pid: u32, stream: &str, line: &str) {
    if !asked() {
        return;
    }
    write(&format!("{stream} pid {pid} {line}"));
}

/// One-word kind for a launch line; any `MediaType` other than Video/NativeVideo/Audio is `"other"`,
/// `None` is `"unstated"`.
fn the_kinds_word(kind: Option<MediaType>) -> &'static str {
    match kind {
        Some(MediaType::Video) => "video",
        Some(MediaType::NativeVideo) => "native-video",
        Some(MediaType::Audio) => "audio",
        Some(_) => "other",
        None => "unstated",
    }
}

/// The `launch` line: engine, kind, file name, resolved level, audio form, pinned flag.
///
/// CONTRACT: `volume` is the launch's resolved level (percent 0..=100); `gain` is the measured
/// loudness gain passed to `video_launch::AudioForm::of`; `pinned` prints as `0`/`1`; the file is
/// `pin_trace::path_name` (name only, `-` when none), so no folder path reaches the log.
///
/// WHY separate from the engine line: this records the app's decision, written before either
/// player route starts; what the player actually did is read back later (`watch_the_engine`).
/// XREF: caller `src/ui/preview_window/video_playback.rs` (mpv/ffplay routes only; the media
/// engine route never reaches it); form words in `video_launch::AudioForm::word`.
pub(super) fn a_launch(
    engine: Engine,
    kind: Option<MediaType>,
    path: &Path,
    volume: u32,
    gain: Option<f64>,
    pinned: bool,
) -> String {
    format!(
        "launch engine {} kind {} file {} volume {} form {} pinned {}",
        engine.word(),
        the_kinds_word(kind),
        super::pin_trace::path_name(path),
        volume,
        AudioForm::of(engine, volume, gain).word(engine),
        pinned as u8,
    )
}

/// Verdict from mpv's own answers; the discriminator this module exists for.
///
/// ORDER: `EngineAnswers::verdict` checks `aid` (`None` => `Unanswered`, `"no"` => `NoTrack`), then
/// `an_output_opened` (`NoDevice`), then `told_to_be_quiet` (`Silent`), else `Heard`. `SessionMuted`
/// is never returned by `verdict`: `audio_session::Seen::the_verdict_of` folds it into `Heard`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Verdict {
    /// `aid == "no"`: no track selected, so the player never asks the device for a session
    /// (launch road).
    NoTrack,
    /// Track selected but `an_output_opened` false: device refused, `null` fallback, or output not
    /// up yet; leaves nothing in the mixer.
    NoDevice,
    /// Track + real output, not told to be quiet; also unknown `volume`/`mute`, and a launch that
    /// asked for no audio (`mpv_launched_without_audio(asked)`). Default verdict.
    Heard,
    /// Track + real output + player told to be quiet (`volume <= 0.0` or `mute == true`) while the
    /// launch asked a level; third road, every other answer reads sound
    /// (`EngineAnswers::told_to_be_quiet`).
    Silent,
    /// `Heard` player answers + Windows session muted (`mixer 1.000 mute yes` under `volume 94 mute
    /// no`; captured run 2 of 18 players). Fourth road; cure is session-only
    /// (`audio_session::look_and_cure`), folded in by `audio_session::Seen::the_verdict_of`.
    SessionMuted,
    /// `aid` unanswered (no pipe reply or property absent); says nothing about sound, so the guard
    /// may re-ask but never cures.
    Unanswered,
}

/// Six answers read from a started mpv; `None` for any property that did not answer.
///
/// Four are the track and output (`aid`, `audio_device`, `current_ao`, `audio_out_params`); two are
/// the player's own level (`volume`, `mute`), distinct from the launch level (`asked`) and the
/// whole basis of `Verdict::Silent`.
#[derive(Clone, Default, Debug)]
pub(super) struct EngineAnswers {
    /// `aid` property: `"no"`, `"auto"`, or the selected track; `None` = unanswered.
    pub(super) aid: Option<String>,
    /// `audio-device`: the device asked for (an option), not what opened; `"auto"` on every launch
    /// here (`video_launch::mpv_args` names none) and after `audio_guard`'s `AskForADevice` cure
    /// (`mpv_ipc::ask_for_an_audio_device`). Read beside `current-ao` for requested vs actual.
    pub(super) audio_device: Option<String>,
    /// `current-ao`: output driver actually in use (`wasapi`, ...) or `"null"` fallback; `None` =
    /// unanswered. Not the `ao` option.
    pub(super) current_ao: Option<String>,
    /// `audio-out-params`: JSON node of what the output is playing at; the `null` fallback reports
    /// it too.
    pub(super) audio_out_params: Option<String>,
    /// `volume`: the player's own level (mpv percent as `f64`, e.g. `100.000000`), not the launch
    /// level. `0` on a launch that asked 100 means something else silenced it (a per-file option on
    /// a resident, or mute).
    pub(super) volume: Option<f64>,
    /// `mute`: mpv's own mute flag; silences at any `volume` while every other answer reads sound.
    pub(super) mute: Option<bool>,
}

impl EngineAnswers {
    /// Whether mpv actually opened a real audio output.
    ///
    /// CONTRACT: named non-empty `current-ao` other than `"null"` => true iff `audio_out_params` is
    /// `Some`; `current-ao` missing/empty => fall back to `audio_out_params.is_some()`. `"null"`
    /// (mpv's fallback) is never an output: it makes no session and still reports
    /// `audio-out-params`, so the driver name, not params alone, is the discriminator.
    ///
    /// WHY: `ao` (the option) is never set by `video_launch::mpv_args` and answers the empty list
    /// `[]`, not the empty string; a captured run of the old `ao` question read every launch as
    /// heard, `null` fallbacks included, so the guard could never fire. An unanswered `current-ao`
    /// keeps the params-only answer: an unanswerable question is not a failed device, and the
    /// ladder's last rung (a relaunch) must never fire on an unknown.
    pub(super) fn an_output_opened(&self) -> bool {
        match self.current_ao.as_deref() {
            Some(driver) if !driver.is_empty() => {
                driver != "null" && self.audio_out_params.is_some()
            }
            _ => self.audio_out_params.is_some(),
        }
    }

    /// Whether mpv reports itself silenced: `volume <= 0.0` or `mute == true`.
    ///
    /// CONTRACT: does not check that an output is open; `verdict` calls it only after
    /// `an_output_opened()`. `None` volume and `None`/`Some(false)` mute are not silence (an unknown
    /// is never cured).
    fn told_to_be_quiet(&self) -> bool {
        self.volume.is_some_and(|level| level <= 0.0) || self.mute == Some(true)
    }

    /// Classify these answers for a launch that asked for `asked` (percent 0..=100; see `Verdict`).
    ///
    /// ORDER: `aid` first (`None` => `Unanswered`, `"no"` => `NoTrack`, outranking any driver
    /// answer), then `an_output_opened` (`NoDevice`), then `told_to_be_quiet` (`Silent`) only when
    /// `!video_launch::mpv_launched_without_audio(asked)` (asked > 0), else `Heard`.
    ///
    /// WHY `asked` matters: a player at `volume 0` on a launch that asked level 0 is the setting's
    /// silence, not a fault to heal; `mpv_launched_without_audio` is the same rule `AudioForm` uses.
    /// Never returns `SessionMuted` (see `Verdict`).
    pub(super) fn verdict(&self, asked: u32) -> Verdict {
        let Some(aid) = self.aid.as_deref() else {
            return Verdict::Unanswered;
        };

        if aid == "no" {
            return Verdict::NoTrack;
        }

        if !self.an_output_opened() {
            return Verdict::NoDevice;
        }

        if !super::video_launch::mpv_launched_without_audio(asked) && self.told_to_be_quiet() {
            return Verdict::Silent;
        }

        Verdict::Heard
    }

    /// Whether these answers have the shape of a player still opening its output: non-empty
    /// `current-ao` other than `"null"` with no `audio_out_params` yet.
    ///
    /// WHY: a driver in use with nothing playing through it is a player mid-open as readily as a
    /// refused device; a captured run read this shape 548 ms after launch. `audio_guard` gives it
    /// one spare read before writing `audio-device auto`
    /// (`src/ui/preview_window/audio_guard.rs::the_step_of_a_read`).
    ///
    /// Not `an_output_opened`'s question: `"null"`, absent, and empty `current-ao` return false here
    /// (they are answers, so the guard acts on them on the first read; see `audio_guard::the_step`).
    pub(super) fn a_driver_with_no_params(&self) -> bool {
        match self.current_ao.as_deref() {
            Some(driver) => {
                !driver.is_empty() && driver != "null" && self.audio_out_params.is_none()
            }
            None => false,
        }
    }

    /// Whether another ask could change the verdict: true only for `Unanswered` and `NoDevice`.
    ///
    /// A `NoDevice` includes mpv's `null` fallback, which `audio_guard`'s device rung can reload out
    /// of; `NoTrack`, `Heard` and `Silent` stop the trace's retry loop.
    fn may_answer_differently(&self, asked: u32) -> bool {
        match self.verdict(asked) {
            Verdict::Unanswered | Verdict::NoDevice => true,
            Verdict::NoTrack | Verdict::Heard | Verdict::Silent => false,
            // Unreachable from `verdict`, kept exhaustive: what is muted is the session, and
            // re-asking the player cannot find it (`audio_session::look_and_cure`).
            Verdict::SessionMuted => false,
        }
    }
}

/// Trace word for a verdict (`no-track`, `no-device`, `heard`, `silent`, `session-muted`,
/// `unanswered`); shared by `the_engine_truth` and the guard's read-back/give-up lines
/// (`src/ui/preview_window/audio_guard.rs::{a_read_back, a_give_up}`).
///
/// `no-device` covers a refused device and a driver named without params yet (the guard re-reads
/// before writing: `EngineAnswers::a_driver_with_no_params`); `silent` is the player's own
/// level/mute; `session-muted` is Windows' session mute under a player reporting sound.
pub(super) fn the_verdict_word(verdict: Verdict) -> &'static str {
    match verdict {
        Verdict::NoTrack => "no-track",
        Verdict::NoDevice => "no-device",
        Verdict::Heard => "heard",
        Verdict::Silent => "silent",
        Verdict::SessionMuted => "session-muted",
        Verdict::Unanswered => "unanswered",
    }
}

/// A player-reported level, or `-` when unanswered (`{f64}` Display: `100` for 100.0, `0`).
pub(super) fn the_level_word(level: Option<f64>) -> String {
    level.map_or_else(|| "-".to_string(), |level| format!("{level}"))
}

/// A player-reported flag as `yes`/`no`, or `-` when unanswered.
pub(super) fn the_flag_word(flag: Option<bool>) -> String {
    match flag {
        Some(true) => "yes".to_string(),
        Some(false) => "no".to_string(),
        None => "-".to_string(),
    }
}

/// The `engine truth` line: mpv's six answers beside the launch level `asked`, plus the verdict.
///
/// UNIT: `asked` is launch level, `volume`/`mute` the player's own, `audio-device` the requested
/// device, `current-ao` the driver in use; unanswered properties print `-`. `asked 100 volume 0 mute
/// no` is a film the app gave a level to and a player not at it (third road).
///
/// `no-track` = launch gave no track; `no-device` = track with no output opened; `silent` = output
/// open and player told to be quiet.
pub(super) fn the_engine_truth(pid: u32, asked: u32, answers: &EngineAnswers) -> String {
    let said = |answer: &Option<String>| answer.clone().unwrap_or_else(|| "-".to_string());
    format!(
        "engine truth mpv pid {pid} asked {asked} volume {} mute {} aid {} audio-device {} \
         current-ao {} audio-out-params {} verdict {}",
        the_level_word(answers.volume),
        the_flag_word(answers.mute),
        said(&answers.aid),
        said(&answers.audio_device),
        said(&answers.current_ao),
        said(&answers.audio_out_params),
        the_verdict_word(answers.verdict(asked)),
    )
}

/// The `kill` line for the held-player road: `kill {road} pid {pid} confirmed {yes|no|-}`.
///
/// CONTRACT: `road` is the caller's word (`"player"` at the only production call,
/// `src/ui/preview_window/video_playback.rs::kill_player_process`); `confirmed` comes from a
/// zero-timeout wait on the held handle (`video_playback::PlayerProcess::exit_confirmed`):
/// `Some(true)`/`Some(false)`/`None`, where `None` = no handle this app can ask about (`Served`
/// resident or test `Noted` player), printed `-`.
///
/// WHY: an unconfirmed kill may still hold an audio endpoint the next player must get past; the
/// answer is recorded, not assumed, and nothing is waited for.
///
/// GOTCHA: the other kill road does not call this fn:
/// `src/app/engine_processes.rs::terminate_verified` writes its own
/// `kill {image} pid {pid} confirmed {0|1}` line through
/// `crate::ui::preview_window::note_a_playback_trace_line`.
pub(super) fn a_kill(pid: u32, confirmed: Option<bool>, road: &str) -> String {
    let confirmed = match confirmed {
        Some(true) => "yes",
        Some(false) => "no",
        None => "-",
    };
    format!("kill {road} pid {pid} confirmed {confirmed}")
}

/// Delay before the trace's first engine ask. UNIT: ms (350).
/// WHY: mpv creates its IPC pipe 40-211 ms after spawn (40 warm, 211 cold; `mpv_ipc` notes) and
/// selects tracks as the file opens after that.
const ENGINE_SETTING_UP: Duration = Duration::from_millis(350);

/// Ask count and gap for the engine probe: first ask after `ENGINE_SETTING_UP`, then up to 3 more
/// `BETWEEN_ASKS` apart, stopping early once `may_answer_differently` is false.
/// UNIT: `ENGINE_ASKS` = 4 asks; `BETWEEN_ASKS` = 300 ms.
/// WHY: a verdict read before the pipe/track/device answers would invent road two via the trace
/// itself; 4 asks past a device open or header read stay inside a film's first second.
const ENGINE_ASKS: usize = 4;
const BETWEEN_ASKS: Duration = Duration::from_millis(300);

/// Per-property open/retry budget offered to mpv's IPC pipe. UNIT: ms (400).
/// Passed as `within` to `mpv_ipc::get_property_within` (the reply read is bounded separately by
/// `mpv_ipc::READ_WAIT`); a property that does not answer is `None`, and a missing `aid` makes the
/// verdict `Unanswered` rather than a guess.
const AN_ANSWER_WAIT: Duration = Duration::from_millis(400);

/// Start the traced sound probe for a just-started mpv (`pid`) at launch level `volume`
/// (percent 0..=100): spawn `audio_session::watch_the_mixer(pid)` and a `playback-engine` thread.
///
/// CONTRACT: no-op (no thread, no read, no pipe opened) unless `asked()`; mpv route only
/// (`src/ui/preview_window/video_playback.rs` start and resident-serve paths). The thread sleeps
/// `ENGINE_SETTING_UP`, asks up to `ENGINE_ASKS` times (`BETWEEN_ASKS` apart) until
/// `may_answer_differently` is false, then writes one `engine truth` line.
pub(super) fn watch_the_engine(pid: u32, volume: u32) {
    if !asked() {
        return;
    }

    // The session half (Windows mixer state for this pid) is spawned by `watch_the_mixer`; both
    // threads start at launch so a healthy film is logged beside a silent one. A captured run's
    // silent film answered all six questions identically to the twelve heard launches beside it.
    super::audio_session::watch_the_mixer(pid);

    let _ = std::thread::Builder::new()
        .name("playback-engine".to_string())
        .spawn(move || {
            std::thread::sleep(ENGINE_SETTING_UP);

            let mut answers = EngineAnswers::default();
            for asking in 0..ENGINE_ASKS {
                if asking > 0 {
                    std::thread::sleep(BETWEEN_ASKS);
                }
                answers = ask_the_engine(pid);
                if !answers.may_answer_differently(volume) {
                    break;
                }
            }

            write(&the_engine_truth(pid, volume, &answers));
        });
}

/// Ask mpv the six audio properties, each through `mpv_ipc::get_property_within` with
/// `AN_ANSWER_WAIT`, and parse `volume`/`mute`; one place these six are read.
///
/// Callers: `watch_the_engine`'s `playback-engine` thread (up to `ENGINE_ASKS` reads per launch)
/// and `audio_guard`'s probe thread on every guard read (initial, ask-again, and after every rung;
/// `src/ui/preview_window/audio_guard.rs::spawn_probe`).
///
/// GOTCHA: `current-ao` is the driver in use; `ao` is the option, never set by a video launch
/// (`video_launch::mpv_args`; only `bubble_stream::mpv_stream_args` passes `--ao=null` and it is
/// untraced) and answers `[]`. `audio-device` is the requested device (absent on old builds => `-`,
/// verdicts unchanged). `volume`/`mute` are mpv's own, not the launch's.
pub(super) fn ask_the_engine(pid: u32) -> EngineAnswers {
    EngineAnswers {
        aid: super::mpv_ipc::get_property_within(pid, "aid", AN_ANSWER_WAIT),
        audio_device: super::mpv_ipc::get_property_within(pid, "audio-device", AN_ANSWER_WAIT),
        current_ao: super::mpv_ipc::get_property_within(pid, "current-ao", AN_ANSWER_WAIT),
        audio_out_params: super::mpv_ipc::get_property_within(
            pid,
            "audio-out-params",
            AN_ANSWER_WAIT,
        ),
        volume: the_number_said(super::mpv_ipc::get_property_within(
            pid,
            "volume",
            AN_ANSWER_WAIT,
        )),
        mute: the_flag_said(super::mpv_ipc::get_property_within(
            pid,
            "mute",
            AN_ANSWER_WAIT,
        )),
    }
}

/// Parse mpv's scalar property reply (`100.000000`, `0`); `None` for no reply or unparsable
/// (absent property on an older build).
fn the_number_said(answer: Option<String>) -> Option<f64> {
    answer?.trim().parse().ok()
}

/// Parse mpv's boolean reply (`true`/`false`, also `yes`/`no`); `None` for no reply or anything
/// else.
fn the_flag_said(answer: Option<String>) -> Option<bool> {
    match answer?.trim() {
        "true" | "yes" => Some(true),
        "false" | "no" => Some(false),
        _ => None,
    }
}

// Test-build line recorder: every `note_playback_trace!` line on this thread, independent of
// `RHP_PLAYBACK_TRACE`, so tests assert on the road rather than on a log file. Same seam as
// `pin_trace::NOTED` and `mpv_ipc::NOTED` (both global `Mutex<Vec<String>>`).
//
// INVARIANT: thread-local (`RefCell<Vec<String>>`), unlike those two global tables: launches and
// guard reads from parallel tests would otherwise contaminate each other. GOTCHA: only the macro
// records here; direct `write()` calls (including those on spawned `playback-engine` /
// `playback-mixer` / `player-log` threads) never reach this thread's `NOTED`.
#[cfg(test)]
thread_local! {
    static NOTED: std::cell::RefCell<Vec<String>> = const { std::cell::RefCell::new(Vec::new()) };
}

/// Push one line into this thread's `NOTED` (test builds only; see `NOTED`).
#[cfg(test)]
pub(super) fn note_a_line_for_a_test(line: String) {
    NOTED.with(|noted| noted.borrow_mut().push(line));
}

/// Clone this thread's `NOTED` lines (test builds only).
#[cfg(test)]
pub(super) fn noted_lines() -> Vec<String> {
    NOTED.with(|noted| noted.borrow().clone())
}

/// Clear this thread's `NOTED` before a test (test builds only).
#[cfg(test)]
pub(super) fn clear_noted() {
    NOTED.with(|noted| noted.borrow_mut().clear());
}

/// Write one trace line: formats and writes only when `asked()`, and always formats/pushes to this
/// thread's `NOTED` under `cfg(test)` (see `NOTED`).
///
/// GOTCHA: does not check `wanted()`; callers gate expensive trace-only locals with `wanted()`
/// themselves (`video_playback.rs` kill line). In a test build with `RHP_PLAYBACK_TRACE` set the
/// format runs twice.
///
/// XREF: uses `$crate::ui::preview_window::playback_trace::*` rather than `super::` (unlike
/// `pin_trace::note_pin_trace!`) because this module's own tests invoke the macro too, where
/// `super::playback_trace` does not resolve.
macro_rules! note_playback_trace {
    ($($line:tt)*) => {{
        if $crate::ui::preview_window::playback_trace::asked() {
            $crate::ui::preview_window::playback_trace::write(&format!($($line)*));
        }
        #[cfg(test)]
        $crate::ui::preview_window::playback_trace::note_a_line_for_a_test(format!($($line)*));
    }};
}

pub(super) use note_playback_trace;

#[cfg(test)]
mod tests {
    use super::*;

    /// One rule both launches share: only mpv at level 0 gets no track; ffplay keeps its track at
    /// every level and is turned down at the mixer.
    #[test]
    fn a_level_of_nothing_is_no_track_on_mpv_and_a_level_on_ffplay() {
        assert_eq!(AudioForm::of(Engine::Mpv, 0, None), AudioForm::NoTrack);
        assert_eq!(
            AudioForm::of(Engine::Mpv, 0, Some(1.5)),
            AudioForm::NoTrack,
            "a muted film is not normalised, since there is nothing to hear"
        );
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 0, None),
            AudioForm::Level {
                level: 0,
                gain: None
            },
            "FFmpeg's player plays its track at mixer 0.0 rather than being given no track"
        );
        assert_eq!(
            AudioForm::of(Engine::Mpv, 40, None),
            AudioForm::Level {
                level: 40,
                gain: None
            }
        );
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 100, Some(1.25)),
            AudioForm::Level {
                level: 100,
                gain: Some(1.25)
            }
        );
    }

    /// `AudioForm::word` names each player's own spelling: mpv percent, ffplay mixer
    /// (`audio_session::ask_the_mixer`).
    #[test]
    fn a_form_is_named_by_the_flag_the_player_is_actually_given() {
        assert_eq!(AudioForm::NoTrack.word(Engine::Mpv), "aid=no");
        assert_eq!(
            AudioForm::of(Engine::Mpv, 40, None).word(Engine::Mpv),
            "volume=40 gain=none"
        );
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 40, Some(1.25)).word(Engine::Ffplay),
            "mixer=40 gain=1.2500"
        );
    }

    /// ffplay gets the file's measured gain and never the app's level (that is its mixer session's);
    /// no measured gain => no filter.
    #[test]
    fn ffmpegs_player_is_given_its_gain_and_never_the_apps_level() {
        assert_eq!(AudioForm::NoTrack.ffplay_filter(), None);
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 40, None).ffplay_filter(),
            None
        );
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 0, Some(1.5)).ffplay_filter(),
            Some("volume=1.5000".to_string()),
            "the gain is the filter's whole job, at a level of nothing as much as any other"
        );
        assert_eq!(
            AudioForm::of(Engine::Ffplay, 100, Some(1.25)).ffplay_filter(),
            Some("volume=1.2500".to_string())
        );
    }

    /// `EngineAnswers::verdict` discriminator: missing `aid` => `Unanswered`; `"no"` => `NoTrack`;
    /// track with no real output (`None`, `"null"`, or driver without params) => `NoDevice`; named
    /// driver + params (`wasapi`) => `Heard`.
    #[test]
    fn the_engines_answers_are_read_as_the_road_a_silent_film_took() {
        let answers =
            |aid: Option<&str>, current_ao: Option<&str>, params: Option<&str>| EngineAnswers {
                aid: aid.map(str::to_string),
                audio_device: None,
                current_ao: current_ao.map(str::to_string),
                audio_out_params: params.map(str::to_string),
                ..Default::default()
            };

        assert_eq!(answers(None, None, None).verdict(40), Verdict::Unanswered);
        assert_eq!(
            answers(Some("no"), None, None).verdict(40),
            Verdict::NoTrack,
            "no track selected is the launch's own doing, whatever the device would have done"
        );
        assert_eq!(
            answers(Some("1"), None, None).verdict(40),
            Verdict::NoDevice,
            "a track picked and no output opened from it is the device, not the launch"
        );
        assert_eq!(
            answers(Some("1"), Some("wasapi"), None).verdict(40),
            Verdict::NoDevice,
            "a driver named with nothing playing through it is not yet an output"
        );
        assert_eq!(
            answers(Some("1"), Some("null"), Some("{")).verdict(40),
            Verdict::NoDevice,
            "mpv's fallback to a null output makes no session either"
        );
        assert_eq!(
            answers(
                Some("auto"),
                Some("wasapi"),
                Some(r#"{"samplerate":48000}"#)
            )
            .verdict(40),
            Verdict::Heard
        );
    }

    /// Third road: track + open output + params, but player `volume` 0 or `mute` true => `Silent`.
    /// `asked` decides: the same answers on a launch at level 0 are the setting's silence, and
    /// unknown `volume`/`mute` is `Heard` (no cure on an unknown). `Silent` stops re-asking.
    #[test]
    fn a_player_at_nothing_or_muted_is_silent_and_never_heard() {
        let open = |volume: Option<f64>, mute: Option<bool>| EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume,
            mute,
        };

        assert_eq!(
            open(Some(0.0), Some(false)).verdict(100),
            Verdict::Silent,
            "an open output at a level of nothing is a film nobody can hear"
        );
        assert_eq!(
            open(Some(100.0), Some(true)).verdict(100),
            Verdict::Silent,
            "a mute silences a film at the very level it was asked for"
        );
        assert_eq!(
            open(Some(0.0), None).verdict(100),
            Verdict::Silent,
            "a mute that answered nothing does not unmake a level of nothing"
        );
        assert_eq!(
            open(Some(100.0), Some(false)).verdict(100),
            Verdict::Heard,
            "the level asked for, unmuted, is the film this whole ladder is not for"
        );
        assert_eq!(
            open(None, None).verdict(100),
            Verdict::Heard,
            "a build that answers neither property is not a film told to be quiet: no cure is \
             written on an unknown"
        );
        assert!(
            !open(Some(0.0), Some(false)).may_answer_differently(100),
            "a player that said where its level stands is asked no further"
        );
    }

    /// A launch that legitimately asked for no audio (`asked == 0`,
    /// `mpv_launched_without_audio`) is never `Silent`: `aid == "no"` => `NoTrack`; a track asked
    /// back on that player => `Heard`.
    #[test]
    fn a_launch_that_asked_for_no_audio_never_reads_as_silent() {
        let no_track = EngineAnswers {
            aid: Some("no".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(0.0),
            mute: Some(true),
            ..Default::default()
        };
        assert_eq!(
            no_track.verdict(0),
            Verdict::NoTrack,
            "a level of nothing is no track at all, which is the launch's own form"
        );

        // Track asked back on that player: output open, level still 0, and still not a fault to
        // heal — the launch asked for none.
        let asked_back = EngineAnswers {
            aid: Some("auto".to_string()),
            volume: Some(0.0),
            ..no_track
        };
        assert_eq!(
            asked_back.verdict(0),
            Verdict::Heard,
            "a launch begun without audio is never read as a film to be cured"
        );
    }

    /// Regression for asking `ao` instead of `current-ao`: mpv's `null` fallback still reports
    /// `audio-out-params`, so `current-ao == "null"` must read `NoDevice` (`an_output_opened` false).
    /// `ao` (option, never set) answered `[]` on every launch of a captured run and read as `Heard`.
    #[test]
    fn a_null_on_current_ao_is_the_device_even_with_the_params_beside_it() {
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("null".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            ..Default::default()
        };

        assert_eq!(answers.verdict(40), Verdict::NoDevice);
        assert!(
            !answers.an_output_opened(),
            "a null output makes no session, so nothing was heard"
        );
    }

    /// Real driver + params + level above 0 + unmuted => `Heard` (ends the guard's ladder without a
    /// write).
    #[test]
    fn a_driver_on_current_ao_with_the_params_is_a_film_that_was_heard() {
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(100.0),
            mute: Some(false),
        };

        assert_eq!(answers.verdict(100), Verdict::Heard);
    }

    /// Unknown `current-ao` is not a failed device: params alone decide (`Heard`), because the
    /// ladder's last rung relaunches and must not fire on an unknown.
    #[test]
    fn a_current_ao_that_answers_nothing_at_all_is_read_by_the_params_alone() {
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            current_ao: None,
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            ..Default::default()
        };

        assert_eq!(answers.verdict(40), Verdict::Heard);
        assert!(
            !answers.may_answer_differently(40),
            "a heard film is not asked about again"
        );
    }

    /// `a_driver_with_no_params` shape: non-empty `current-ao` != `"null"` with no params. Captured
    /// run read this 548 ms after launch; guard reads it once more before writing
    /// `audio-device auto`. `null`, absent/empty `current-ao`, and driver + params are not that shape.
    #[test]
    fn a_driver_named_with_nothing_playing_through_it_is_a_player_still_opening() {
        let answers = |current_ao: Option<&str>, params: Option<&str>| EngineAnswers {
            aid: Some("1".to_string()),
            current_ao: current_ao.map(str::to_string),
            audio_out_params: params.map(str::to_string),
            ..Default::default()
        };

        assert!(
            answers(Some("wasapi"), None).a_driver_with_no_params(),
            "a driver in use with nothing playing through it is a player mid-open as readily as a \
             film whose device was refused"
        );
        assert!(
            !answers(Some("wasapi"), Some(r#"{"samplerate":48000}"#)).a_driver_with_no_params(),
            "an output that named what it plays at is open"
        );
        assert!(
            !answers(Some("null"), None).a_driver_with_no_params(),
            "the fallback is not a device being opened"
        );
        assert!(
            !answers(None, None).a_driver_with_no_params(),
            "a build that answers nothing is not a player mid-open, so it takes its rung at once"
        );
        assert!(
            !answers(Some(""), None).a_driver_with_no_params(),
            "an empty answer is no driver at all"
        );
    }

    /// Order: `aid == "no"` => `NoTrack` whatever the driver says; missing `aid` => `Unanswered`
    /// rather than `NoTrack`.
    #[test]
    fn no_track_outranks_the_driver_and_no_answer_is_no_answer() {
        let no_track_but_heard = EngineAnswers {
            aid: Some("no".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            ..Default::default()
        };
        assert_eq!(
            no_track_but_heard.verdict(40),
            Verdict::NoTrack,
            "a track the launch never gave the player is the launch's road, sound or no sound"
        );

        let no_answer_but_heard = EngineAnswers {
            aid: None,
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            ..Default::default()
        };
        assert_eq!(
            no_answer_but_heard.verdict(40),
            Verdict::Unanswered,
            "an `aid` of `-` says nothing about the sound, so nothing may be done about it"
        );
    }

    /// `may_answer_differently`: true only for `Unanswered` and `NoDevice` (including the `null`
    /// fallback the device cure can reload out of); false once any verdict is reached.
    #[test]
    fn a_player_that_answered_is_not_asked_again() {
        let answers =
            |aid: Option<&str>, current_ao: Option<&str>, params: Option<&str>| EngineAnswers {
                aid: aid.map(str::to_string),
                current_ao: current_ao.map(str::to_string),
                audio_out_params: params.map(str::to_string),
                ..Default::default()
            };
        let heard = Some(r#"{"samplerate":48000}"#);

        assert!(
            answers(None, None, None).may_answer_differently(40),
            "nothing yet"
        );
        assert!(
            answers(Some("1"), None, None).may_answer_differently(40),
            "a track whose output has not come up yet"
        );
        assert!(
            answers(Some("1"), Some("null"), heard).may_answer_differently(40),
            "a fallback the device cure may still reload out of"
        );
        assert!(!answers(Some("no"), None, None).may_answer_differently(40));
        assert!(!answers(Some("1"), Some("wasapi"), heard).may_answer_differently(40));
        assert!(
            !answers(Some("1"), None, heard).may_answer_differently(40),
            "a driver nothing can name with the params of an output beside it is heard"
        );
    }

    /// Launch line + engine-truth line format: launch records level/form; engine line records the six
    /// answers; `audio-device` is requested, `current-ao` actual; `asked` and `volume` are distinct.
    #[test]
    fn a_launch_and_the_engine_are_two_lines_about_one_film() {
        let line = a_launch(
            Engine::Mpv,
            Some(MediaType::Video),
            Path::new("a-film.mkv"),
            0,
            None,
            true,
        );
        assert_eq!(
            line,
            "launch engine mpv kind video file a-film.mkv volume 0 form aid=no pinned 1",
            "a level of nothing is written as the flag the player was handed, and the loading folder \
             is not part of a line"
        );

        let answers = EngineAnswers {
            aid: Some("no".to_string()),
            current_ao: None,
            audio_out_params: None,
            ..Default::default()
        };
        assert_eq!(
            the_engine_truth(7, 0, &answers),
            "engine truth mpv pid 7 asked 0 volume - mute - aid no audio-device - current-ao - \
             audio-out-params - verdict no-track"
        );

        // No output opened: `audio-device` is the request, `current-ao` the missing driver.
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: None,
            audio_out_params: None,
            ..Default::default()
        };
        assert_eq!(
            the_engine_truth(9, 40, &answers),
            "engine truth mpv pid 9 asked 40 volume - mute - aid 1 audio-device auto current-ao - \
             audio-out-params - verdict no-device",
            "a launch that gave a level and a playlist that opened no output is the device's road"
        );

        // Two levels, two words: launch `asked` vs player `volume`/`mute` (third road).
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(0.0),
            mute: Some(false),
        };
        assert_eq!(
            the_engine_truth(11, 100, &answers),
            "engine truth mpv pid 11 asked 100 volume 0 mute no aid 1 audio-device auto \
             current-ao wasapi audio-out-params {\"samplerate\":48000} verdict silent",
            "a player at nothing on a launch that asked for 100 is the film that was open and told \
             to be quiet"
        );
    }

    /// `a_kill`: `confirmed yes`/`no`, `-` when no handle to ask; `road` word printed verbatim.
    #[test]
    fn a_kill_is_written_down_with_the_answer_it_got_and_nothing_invented() {
        assert_eq!(
            a_kill(21, Some(true), "player"),
            "kill player pid 21 confirmed yes"
        );
        assert_eq!(
            a_kill(21, Some(false), "player"),
            "kill player pid 21 confirmed no"
        );
        assert_eq!(
            a_kill(21, None, "swept"),
            "kill swept pid 21 confirmed -",
            "a process this app holds no handle to has nothing to confirm"
        );
    }

    /// `note_playback_trace!` records on this thread's `NOTED` even when the log is off.
    #[test]
    fn a_launchs_line_is_written_where_the_trace_asks_for_it() {
        clear_noted();

        note_playback_trace!(
            "{}",
            a_launch(
                Engine::Ffplay,
                Some(MediaType::Video),
                Path::new("a-film.mkv"),
                40,
                None,
                false,
            )
        );

        assert_eq!(
            noted_lines(),
            vec![
                "launch engine ffplay kind video file a-film.mkv volume 40 form \
                  mixer=40 gain=none pinned 0"
                    .to_string()
            ],
            "one line per launch, and the form is the one the arguments are built from"
        );
        clear_noted();
    }

    /// `write_to`: one latch appends both lines; a fresh latch truncates the file (a run's log is its
    /// own) and every line is flushed.
    #[test]
    fn a_run_keeps_its_own_lines_and_a_fresh_start_makes_the_file_over() {
        let folder = std::env::temp_dir().join("rust-hover-preview-playback-trace");
        let _ = std::fs::remove_dir_all(&folder);
        let _ = std::fs::create_dir_all(&folder);
        let path = folder.join("rhp-playback-trace.log");

        // Strip the `{stamp} ` prefix to compare line bodies.
        let the_lines = || -> Vec<String> {
            std::fs::read_to_string(&path)
                .unwrap_or_default()
                .lines()
                .map(|line| {
                    line.split_once(' ')
                        .map_or("", |(_, line)| line)
                        .to_string()
                })
                .collect()
        };

        let a_run = Once::new();
        write_to(&path, &a_run, "first line");
        write_to(&path, &a_run, "second line");
        assert_eq!(
            the_lines(),
            vec!["first line", "second line"],
            "two lines written by one process are two lines in its log"
        );

        let a_fresh_start = Once::new();
        write_to(&path, &a_fresh_start, "third line");
        assert_eq!(
            the_lines(),
            vec!["third line"],
            "a new run makes the log over: the last run's lines are not this run's"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
