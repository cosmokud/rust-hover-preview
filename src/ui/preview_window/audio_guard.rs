//! Audio guard: heals a film launched at a level that is playing with no sound.
//!
//! Verdicts are `playback_trace::Verdict` values: the six mpv answers (`aid`, `audio-device`,
//! `current-ao`, `audio-out-params`, `volume`, `mute`) plus one OS session look
//! (`audio_session::look_and_cure`).
//! - `NoTrack`: `aid == "no"` (a launch or resident given `--aid=no`; see `video_launch::AudioForm`).
//!   No track means no Windows audio session. An absent `aid` is `Unanswered`, not `NoTrack` (see
//!   `playback_trace::EngineAnswers::verdict`).
//! - `NoDevice`: track selected, no real output opened (`current-ao` is `"null"`, or
//!   `audio-out-params` absent; a missing/empty `current-ao` falls back to params; see
//!   `playback_trace::EngineAnswers::an_output_opened`).
//! - `Silent`: track + open output + player told to be quiet (`volume <= 0` or `mute == true`; see
//!   `playback_trace::EngineAnswers::told_to_be_quiet`).
//! - `SessionMuted`: player answers `Heard` but Windows' `ISimpleAudioVolume` for its pid is muted
//!   (folded in by `audio_session::Seen::the_verdict_of`). WHY a separate road: two mute switches,
//!   and the player sees only its own; a captured run had 2 of 18 players muted while mpv reported
//!   `volume 94 mute no`, session `mixer 1.000`, `channels 1.000 1.000`.
//!
//! Session cure is not a ladder rung: `audio_session::look_and_cure` runs on the same probe thread,
//! immediately after `playback_trace::ask_the_engine`, on every read and whether or not
//! `RHP_PLAYBACK_TRACE` is set (the trace records, the cure fixes; see `audio_session`).
//! `SetMute(false)` is written when `mute == true` unless `mixer` reads below `A_SLIDER_UP` (0.0005);
//! a missing slider (`None`) still takes the mute off. A slider at ~0 is the user's hand and is left
//! alone (`Cure::TurnedDown`, line `session turned down ... left alone`; `audio_session::the_warrant`).
//! A guard-held level of 0 on mpv (`the_level_moved`) makes the warrant `Cure::Nothing`
//! (`launched_without_audio`), so a still-muted session there is reported `SessionMuted` and left
//! untouched (ffplay at 0 still warrants the cure).
//! `the_step` maps `SessionMuted` to `Step::Nothing`: the ladder
//! writes player properties only and this player's own answers are sound. FFmpeg's player gets no
//! session look (no read-back to attach it to); a traced launch still logs its session line via
//! `audio_session::watch_the_mixer`.
//!
//! Ladder (`the_step`), each rung at most once (`Spent`):
//! 1. `NoTrack` -> `mpv_ipc::ask_for_a_track` (`set_property aid auto`): the launch's own road healed.
//! 2. `NoDevice` -> `mpv_ipc::ask_for_an_audio_device` (`set_property audio-device auto`), which
//!    makes mpv reload its audio output. CONTRACT: a first read of the `opening` shape (real driver
//!    in `current-ao`, no `audio-out-params`;
//!    `playback_trace::EngineAnswers::a_driver_with_no_params`) yields `Step::AskAgain` and spends
//!    `spend.opening`; a second consecutive read of that shape earns the write. That shape is also a
//!    player mid-open (548 ms after launch in a captured run), and reloading the output under a
//!    player about to open it would be the guard's own fault. `aid=no` and `current-ao=null` are
//!    answers, not mid-open: those rungs fire on the first read.
//! 3. `Silent` -> re-assert `Guard::volume` via `mpv_ipc::set_volume` (which also asks `aid` back if
//!    the player was launched audio-off) and then `mpv_ipc::set_muted(pid, false)`.
//! 4. Not heard after the in-place rungs -> `Step::BeginAgain` when `Road::Pin` and `!spend.again`,
//!    else `Step::GiveUp`. A pin relaunches at most once per player's life (`SPENT`):
//!    `pin_playback::begin_the_pinned_film_again_for_its_sound` restarts at the pin's playhead and
//!    existing pause state. The replacement launch is armed with `SPENT` (via `REBIRTH`): one read,
//!    then `Heard`/`SessionMuted` or `GaveUp`.
//!
//! INVARIANT: `Guard::volume` is the level this app last *asked* this player for, not the launch
//! level. `the_level_moved` updates it from app writes only. The guard's own `AskForALevel` write
//! goes through `mpv_ipc::set_volume` while `tick` already holds the `GUARD` lock; recording it
//! there would re-lock `GUARD` (deadlock) and feed the guard its own write. A hand-dragged player at
//! `volume 0` keeps its track (`mpv_ipc::set_volume` only moves the property), so a stale launch
//! level would make the level rung write the launch level back over the hand; with `asked == 0`,
//! `video_launch::mpv_launched_without_audio` makes `verdict` return `Heard` and no rung fires.
//!
//! Hover vs pin (`Road`): a hover ladder has the in-place rungs only (`Road::relaunches() == false`);
//! the resident's player must not pay a cold relaunch (that wait is what `mpv_resident` saves). A
//! pin that adopts a hover player flips the same guard to `Road::Pin` (`a_pin_took_it_over`, called
//! by `pin_film_host::promote_the_hover_film_host`). Each serve re-arms a fresh ladder for the same
//! pid: `reads = 0`, `wants_again = false`, `report = None`.
//!
//! Nothing fights the film: only audio properties are written, and the only player begun is the
//! replacement at the second the pin's clock already says and its existing pause state; no pause
//! toggle, no seek.
//!
//! FFmpeg's player (`Engine::Ffplay`): no pipe, so its ladder is one rung. A guarded launch pipes
//! stderr and drains it (`player_logs::drain_a_players_errors`); a line matching `AUDIO_FAILURES`
//! yields `Report::Spoke` -> `BeginAgain` once, then `GiveUp`. `guarded` excludes hover FFmpeg
//! (`guarded(Ffplay, true, _) == false`), so `the_step_of_a_signature` ignoring `road` is safe. A
//! launch with neither guard nor trace gets `Stdio::null` and no drain thread.
//!
//! WHY no re-read schedule after `Heard`: a removed sparse schedule (+2/+4/+8 s, then every 10 s for
//! the film's length) hunted a never-observed failure mode (heard at first read, silent later);
//! every captured muted film was born muted and caught by the first read. Reads now come only from
//! the arm, the ask-again rung, and reads caused by rungs (`aid`, `audio-device`, level, replacement
//! read-back); every read also looks at the session.
//!
//! Ask-again (`Step::AskAgain`) is bounded by player readiness, not a wall clock:
//! - `Verdict::Unanswered`: re-probe every `AUDIO_SETTLING` until the player says anything (`Heard`,
//!   `SessionMuted`, `NoTrack`, `NoDevice`, `Silent`), up to `ASKS_OF_A_SILENT_PLAYER` re-asks
//!   (`spend.asks`); then `Step::GiveUp`, whose line carries everything known (`a_give_up`).
//! - `NoDevice` with `opening`: one spare read (rung 2).
//!
//! A healthy player is one read and done.
//!
//! Guard end: `Finish::Heard`, `Finish::SessionMuted` or `Finish::GaveUp` traces one line and clears
//! `GUARD`. `Step::BeginAgain` sets `spend.again` and `wants_again`; `tick` returns the path only on a
//! tick with `may_begin_again` (caller `event_loop` passes `pin_swap_hold.is_none()`), after recording
//! `REBIRTH` and clearing `GUARD`. `a_player_ended(pid)` clears `GUARD` for that pid; a probe waking
//! after that or for another pid returns before reading (`still_watched`). `REBIRTH` is one slot
//! taken by the next pin launch: same path -> `SPENT`, any other path -> `Spent::default`.
//!
//! ORDER/threading: the preview loop never waits. `arm` and rung writes spawn `spawn_probe`; the probe
//! thread sleeps `AUDIO_SETTLING`, checks `still_watched(pid)`, asks `playback_trace::ask_the_engine`
//! (six `mpv_ipc::get_property_within` calls, up to `AN_ANSWER_WAIT` each to open the pipe, then a
//! bounded read), calls `audio_session::look_and_cure`, traces `audio_session::a_cure_line`, and
//! stores `Report::Answers` under `GUARD`. `tick` runs on the preview loop and is the only
//! writer/decider; it holds `GUARD` for the whole step.

use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::Duration;

use super::audio_session::Seen;
use super::playback_trace::note_playback_trace;
use super::playback_trace::{EngineAnswers, Verdict};
use super::video_launch::{AudioForm, Engine};

/// Settling wait before a player's sound is first read and before every re-read.
///
/// WHY: a just-begun player has not opened its device yet, and a verdict read in that gap invents
/// rung 2 (`NoDevice`). Same purpose as the trace's `playback_trace::ENGINE_SETTING_UP` (350 ms),
/// slightly longer because this decides what to do to the film rather than only recording it. Also
/// the wait before each ask-again read: an unanswered player needs more of the time it has not had
/// yet (see `ASKS_OF_A_SILENT_PLAYER`).
const AUDIO_SETTLING: Duration = Duration::from_millis(500);

/// Maximum re-asks of a player that has answered nothing at all (`Spent::asks` cap).
///
/// WHY bounded by player readiness, not a wall clock: a 4 GB file on a slow disk can take seconds
/// before mpv creates its audio client, and a guard that read once, saw nothing and gave up would
/// never look at the session that client owns (the mute nothing else sees). So an `Unanswered`
/// player is re-probed after each [`AUDIO_SETTLING`] until it answers anything (`Heard`,
/// `SessionMuted`, `NoTrack`, `NoDevice`, `Silent`); a healthy player is still one read.
///
/// 60 re-asks x 500 ms settling = 30 s after the initial read, plus per-question pipe waits; then
/// `Step::GiveUp` (`a_give_up` carries everything known). The arm read is not counted.
const ASKS_OF_A_SILENT_PLAYER: u8 = 60;

/// Lowercased FFmpeg audio-device failure fragments; nothing else may trigger a relaunch.
///
/// CONTRACT: `names_an_audio_failure` matches with `str::contains` on the `to_ascii_lowercase`d
/// line — substring fragments, not whole-line matches or globs. A fragment matches inside a longer
/// line (e.g. `failed to initialize audio` also matches `Failed to initialize audio filters!`).
/// Other warnings (file open failure, decoder fallback, dropped frame) are absent and never
/// relaunch. WHY strict: a false match burns the player's single relaunch (`SPENT`) and restarts
/// the film.
const AUDIO_FAILURES: [&str; 4] = [
    // ffplay: `Could not open audio device: <driver error>` — SDL refused it (device held by
    // another player, or a driver that would not start).
    "could not open audio device",
    // SDL audio subsystem failed before a device was requested.
    "failed to initialize the sdl audio",
    // FFmpeg audio output initialisation failed.
    "failed to initialize audio",
    // Resampler spelling of the same refusal.
    "could not initialize audio",
];

/// Whether `line` contains any [`AUDIO_FAILURES`] fragment (ASCII case-insensitive).
fn names_an_audio_failure(line: &str) -> bool {
    let line = line.to_ascii_lowercase();
    AUDIO_FAILURES.iter().any(|failure| line.contains(failure))
}

/// Whether a launch is guarded: every film launched at a level — pin road for mpv and ffplay, hover
/// road for mpv only — and no launch where the level itself means no audio.
///
/// `video_launch::launched_without_audio`: only mpv at volume 0 gets `--aid=no` (no ladder needed);
/// ffplay keeps its track at every level and is turned down at the mixer (`audio_session`), so its
/// silence at 0 is still guardable.
///
/// WHY hovers are guarded: the resident is where a stale audio decision lives longest — one mpv
/// process serves file after file, every `loadfile` re-applies per-file options (`--aid=no` among
/// them), and `mpv_ipc::set_volume` only asks the track back when the launch recorded audio as off.
/// Hover ladder = in-place rungs only (`Road::Hover`).
///
/// WHY hover + Ffplay is excluded: ffplay has no in-place rung (nothing can be told to it); its
/// only rung is a relaunch (`the_step_of_a_signature`), which is a pin's. `video_playback` pipes
/// and drains stderr only on launches that are guarded or traced.
pub(super) fn guarded(engine: Engine, for_a_hover: bool, volume: u32) -> bool {
    if super::video_launch::launched_without_audio(engine, volume) {
        return false;
    }
    engine == Engine::Mpv || !for_a_hover
}

/// Which road armed the guard; the only behavioral difference is whether a relaunch rung exists.
///
/// Both roads share one guard and one question set: read result, `Spent` and probe inputs are the
/// same facts on either road (see `the_step`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Road {
    /// Pin film: cured in place, may be begun again once.
    Pin,
    /// Hover film (cold launch or resident serve): cured in place, then left as is.
    Hover,
}

impl Road {
    /// Whether a player at the end of the ladder may be begun again (see `the_step`).
    fn relaunches(self) -> bool {
        self == Self::Pin
    }

    /// Trace word for the road.
    fn word(self) -> &'static str {
        match self {
            Self::Pin => "pin",
            Self::Hover => "hover",
        }
    }
}

/// Rungs a guard has already spent, so no rung is taken twice (see `the_step`).
#[derive(Clone, Copy, Default, PartialEq, Eq, Debug)]
struct Spent {
    /// Re-asks spent on a player that has answered nothing at all (see `ASKS_OF_A_SILENT_PLAYER`);
    /// the arming read does not count. Read against the cap by `the_step`; incremented in `tick`
    /// only when the read's verdict is `Verdict::Unanswered`.
    asks: u8,
    /// Whether the one spare read for the `opening` shape (`NoDevice` with a real driver in
    /// `current-ao` and no `audio-out-params`) has been spent; a second consecutive read asks for
    /// the device (see `EngineAnswers::a_driver_with_no_params`). Set in `the_step_of_a_read`.
    opening: bool,
    /// `aid auto` asked back.
    track: bool,
    /// `audio-device auto` written.
    device: bool,
    /// Guard-held level re-asserted via `mpv_ipc::set_volume`, with `mpv_ipc::set_muted(false)`
    /// beside it.
    level: bool,
    /// The one relaunch spent.
    again: bool,
}

/// Every rung spent, `opening` included: the arm state handed to a replacement player (via
/// `REBIRTH`) so it gets exactly one read — `Heard`/`SessionMuted` ends it, any fault gives up —
/// and a film with no device is never relaunched forever (see `the_rebirth_of`, `the_step`).
const SPENT: Spent = Spent {
    asks: ASKS_OF_A_SILENT_PLAYER,
    opening: true,
    track: true,
    device: true,
    level: true,
    again: true,
};

/// What a player has said and no tick has read yet.
enum Report {
    /// Six mpv answers plus the machine's session look (`playback_trace::ask_the_engine`,
    /// `audio_session::look_and_cure`).
    ///
    /// `seen` is boxed: `Seen` carries session identity strings and neighbours beside the six
    /// answers, and this slot sits in `GUARD` between probe and tick.
    Answers {
        answers: EngineAnswers,
        seen: Box<Seen>,
    },
    /// An FFmpeg stderr line matching `AUDIO_FAILURES`.
    Spoke,
}

/// One rung of the ladder, or an end of it (see `the_step`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Step {
    /// `Heard` / `SessionMuted`, or a report this guard has nothing to say about.
    Nothing,
    /// Re-ask the six questions once more; no property written.
    AskAgain,
    /// `aid` back to `auto` (the launch's own road).
    AskForATrack,
    /// `audio-device` back to `auto`; mpv reloads its audio output.
    AskForADevice,
    /// Re-assert `Guard::volume` and take mpv's own `mute` off.
    AskForALevel,
    /// One new player at the end of the ladder (pin road only).
    BeginAgain,
    /// Nothing left to try; the film plays on as it is.
    GiveUp,
}

/// How a tick's ladder ended, with the read that ended it.
///
/// The give-up ending is written whole with its answers: a film nothing could cure has no reproducer,
/// and `gave up` alone would not say which road ended there (see `a_give_up`).
enum Finish {
    /// Player heard: traces `audio guard heard pid {pid}`.
    Heard,
    /// Player's own answers sound, Windows session still muted: the mixer refused the unmute
    /// (`Cure::Refused`), a mute at a near-zero slider was left alone (`Cure::TurnedDown`), or the
    /// mute was not warranted (`Cure::Nothing`, e.g. mpv guard-held level 0;
    /// `audio_session::the_warrant`). The read-back already carries `verdict session-muted` plus the
    /// session clause, and a refused/turned-down cure wrote its own line at the look
    /// (`audio_session::a_cure_line`); this end traces `audio guard session-muted pid {pid}`, not
    /// `heard`.
    SessionMuted,
    /// Nothing left to try, with the six answers of the last read — `None` for FFmpeg's stream-only
    /// answer (`a_give_up` writes `verdict spoke`).
    GaveUp(Option<EngineAnswers>),
}

/// The one player under guard: launch facts, spent rungs, and last read.
struct Guard {
    /// Player pid; only reports and events matching this pid act on the guard.
    pid: u32,
    /// Film being shown; key for the relaunch path returned by `tick` and the `REBIRTH` match.
    path: PathBuf,
    /// Player engine; mpv and ffplay have different ladders.
    engine: Engine,
    /// Road that armed the guard (see `Road`).
    road: Road,
    /// Level this app last asked this player for: launch level, then updated by `the_level_moved`
    /// (see `Verdict::Silent`). What `AskForALevel` re-asserts and what `verdict` is read against
    /// (0 -> `Heard` via `video_launch::mpv_launched_without_audio`). Not the player's reported
    /// volume (see `playback_trace::EngineAnswers::told_to_be_quiet`).
    volume: u32,
    /// Launch form in `playback_trace::a_launch` words: `aid=no` / `-an`, or level+gain
    /// (`video_launch::AudioForm`). Built once at arm time while level and gain are in hand, so
    /// `a_give_up` reports what was asked rather than what a later read guesses.
    form: String,
    spend: Spent,
    /// Last probe report not yet consumed by `tick`.
    report: Option<Report>,
    /// `Step::BeginAgain` decided (`spend.again` already set) but no tick has launched the replacement
    /// yet. A tick with `may_begin_again == false` (pin picture swapping; caller `event_loop` passes
    /// `pin_swap_hold.is_none()`) leaves it standing; while set, `tick` consumes no report.
    wants_again: bool,
    /// Read-backs taken from this player; `tick` increments before writing the read-back line, whose
    /// trace numbering this is.
    reads: u8,
}

impl Guard {
    /// Switch the guard to `Road::Pin` when a pin adopts this player, whatever road armed it.
    /// Player, reads and `Spent` stay; only the allowed rungs change (relaunch becomes legal; see
    /// free fn `a_pin_took_it_over` and `the_step`).
    fn a_pin_took_it_over(&mut self) {
        self.road = Road::Pin;
    }
}

/// The single armed guard for the one guarded player on screen.
///
/// CONTRACT: the newest `arm` replaces the slot; only events matching `Guard::pid` act on it
/// (`report`, `still_watched`, `the_level_moved`, `a_pin_took_it_over`, `a_player_ended`). A probe
/// for a replaced pid returns at `still_watched`; a same-pid serve re-arms a fresh guard.
static GUARD: Mutex<Option<Guard>> = Mutex::new(None);

/// Relaunch record: film path the ladder just spent `BeginAgain` for, consumed by the next pin
/// launch.
///
/// CONTRACT: one slot; `the_rebirth_of` takes it and arms the next pin guard with `SPENT` iff the
/// launched path matches, else `Spent::default()`. Without it the replacement would start at the top
/// of the ladder and a device-less film would relaunch forever.
/// GOTCHA: if `pin_playback::begin_the_pinned_film_again_for_its_sound` declines the relaunch,
/// nothing clears the slot here; it persists until the next pin launch and matches it if the path is
/// the same. A hover launch never eats it (`the_spend_for` returns `Spent::default()` without
/// taking the slot).
static REBIRTH: Mutex<Option<PathBuf>> = Mutex::new(None);

/// Arm the guard for a player this app just begun, when `guarded` says it is watched.
///
/// Once per launched player: arming here (not in `tick`) means only players this app begun are
/// watched. Replaces `GUARD` under the lock, traces the arm line, and for mpv spawns `spawn_probe`.
///
/// A hover serve re-arms the same pid as a new episode: fresh ladder (`reads = 0`, `wants_again =
/// false`, `report = None`), so nothing of the previous file is carried. `REBIRTH` is pin-only and a
/// hover never takes it (see `the_spend_for`). A probe of the previous serve finds the newer guard
/// for the same pid and reads with its level.
pub(super) fn arm(
    pid: u32,
    path: &Path,
    volume: u32,
    gain: Option<f64>,
    engine: Engine,
    for_a_hover: bool,
) {
    if !guarded(engine, for_a_hover, volume) {
        return;
    }

    let road = if for_a_hover { Road::Hover } else { Road::Pin };
    let guard = the_guard_a_launch_arms(pid, path, volume, gain, engine, road);
    let spend = guard.spend;
    let Ok(mut slot) = GUARD.lock() else {
        return;
    };
    *slot = Some(guard);
    drop(slot);

    note_playback_trace!(
        "audio guard armed pid {pid} engine {} road {} level {volume} file {} rungs {}",
        engine.word(),
        road.word(),
        super::pin_trace::path_name(path),
        if spend == SPENT { "spent" } else { "whole" },
    );

    // mpv has a pipe to ask; FFmpeg's player has none and is read off its drained stderr instead
    // (see `a_players_line`).
    if engine == Engine::Mpv {
        spawn_probe(pid);
    }
}

/// Build the guard one launch arms, with a ladder from its top unless `the_spend_for` hands on spent
/// rungs (pin replacement only).
///
/// A serve is a new episode of the same pid: `reads = 0`, `wants_again = false`, `report = None`;
/// only `spend` can be inherited, and only within one player's life.
fn the_guard_a_launch_arms(
    pid: u32,
    path: &Path,
    volume: u32,
    gain: Option<f64>,
    engine: Engine,
    road: Road,
) -> Guard {
    Guard {
        pid,
        path: path.to_path_buf(),
        engine,
        road,
        volume,
        // Same call the launch line is built from, so a give-up cannot misstate what the player
        // was handed (see `playback_trace::a_launch`).
        form: AudioForm::of(engine, volume, gain).word(engine),
        spend: the_spend_for(road, path),
        report: None,
        wants_again: false,
        reads: 0,
    }
}

/// Spent rungs the guard of this launch starts with.
///
/// Hover: always `Spent::default()`, and `REBIRTH` is not touched — reading it consumes the slot, so
/// a serve must not read a pin's pending relaunch record (see `the_spend_on`).
/// Pin: `the_spend_on(road, the_rebirth_of(path))`.
fn the_spend_for(road: Road, path: &Path) -> Spent {
    match road {
        Road::Hover => Spent::default(),
        Road::Pin => the_spend_on(road, the_rebirth_of(path)),
    }
}

/// Pure Pin/Hover rule behind `the_spend_for` (record passed in so tests can call it without
/// `REBIRTH`): `Pin -> recorded`, `Hover -> Spent::default()`.
///
/// A hover spends nothing on a pin's record: a hover never relaunches, so it must not inherit rungs
/// spent by another film's relaunch or it would be left with no cure at all.
fn the_spend_on(road: Road, recorded: Spent) -> Spent {
    match road {
        Road::Pin => recorded,
        Road::Hover => Spent::default(),
    }
}

/// Take the `REBIRTH` slot (consumed by this read) and compare its path with `path` via
/// `the_spend_of`: same film -> `SPENT`, absent or another film -> `Spent::default()`.
fn the_rebirth_of(path: &Path) -> Spent {
    let recorded = REBIRTH.lock().ok().and_then(|mut slot| slot.take());
    the_spend_of(recorded.as_deref(), path)
}

/// Pure path rule behind `the_rebirth_of`: same path -> `SPENT`, anything else -> `Spent::default()`.
fn the_spend_of(recorded: Option<&Path>, path: &Path) -> Spent {
    if recorded == Some(path) {
        SPENT
    } else {
        Spent::default()
    }
}

/// Ask the player what it did with the sound, on a dedicated `audio-guard` thread.
///
/// ORDER: sleep `AUDIO_SETTLING`, check `still_watched(pid)` (return without reading if the guard is
/// gone or for another pid), `playback_trace::ask_the_engine` (six questions, each offered
/// `AN_ANSWER_WAIT` to open the pipe then a bounded read), `audio_session::look_and_cure`, trace
/// `audio_session::a_cure_line`, store `Report::Answers` via `report`.
///
/// Never on the preview loop (module note). Nothing is retried in-thread: another read only comes
/// from an arm or from a rung spawning a new probe.
fn spawn_probe(pid: u32) {
    let _ = std::thread::Builder::new()
        .name("audio-guard".to_string())
        .spawn(move || {
            std::thread::sleep(AUDIO_SETTLING);
            let Some((asked, engine)) = still_watched(pid) else {
                return;
            };
            let answers = super::playback_trace::ask_the_engine(pid);

            // GOTCHA: the OS session look runs on this same thread straight after the six engine
            // questions, on every read and whether or not `RHP_PLAYBACK_TRACE` is set (trace =
            // recorder, cure = fix; see `audio_session::look_and_cure`). One walk of the mixer per
            // read; its result rides back in the same report as the answers.
            let seen = super::audio_session::look_and_cure(pid, asked, engine);
            if let Some(line) = super::audio_session::a_cure_line(pid, &seen) {
                note_playback_trace!("{line}");
            }

            report(
                pid,
                Report::Answers {
                    answers,
                    seen: Box::new(seen),
                },
            );
        });
}

/// `(volume, engine)` of the guard holding `pid`, or `None` when no guard holds it (see
/// `spawn_probe`).
///
/// The current guard's level is returned, not the arm-time one: a same-pid serve re-arms the level
/// of its new file, and `audio_session::the_warrant` must judge the session against that level and
/// engine (`video_launch::launched_without_audio`), or it would cure a silence the setting chose.
fn still_watched(pid: u32) -> Option<(u32, Engine)> {
    GUARD
        .lock()
        .ok()?
        .as_ref()
        .filter(|guard| guard.pid == pid)
        .map(|guard| (guard.volume, guard.engine))
}

/// Store `what` as the guard's unread report iff the guard holds `pid`; returns whether stored.
/// CONTRACT: overwrites any previous unread report; `false` (and the report is dropped) when no
/// guard is armed or it holds another pid.
fn report(pid: u32, what: Report) -> bool {
    let Ok(mut slot) = GUARD.lock() else {
        return false;
    };
    match slot.as_mut().filter(|guard| guard.pid == pid) {
        Some(guard) => {
            guard.report = Some(what);
            true
        }
        None => false,
    }
}

/// One FFmpeg stderr line from `player_logs::drain_a_players_errors`: if it matches `AUDIO_FAILURES`
/// and `report(pid, Report::Spoke)` lands, traces the signature line.
///
/// Strict match only (see `AUDIO_FAILURES`): a false match burns the player's single relaunch
/// (`SPENT`) and restarts the film.
pub(super) fn a_players_line(pid: u32, line: &str) {
    if !names_an_audio_failure(line) {
        return;
    }
    if report(pid, Report::Spoke) {
        note_playback_trace!("audio guard signature pid {pid} line {line}");
    }
}

/// Switch a hover-armed guard to `Road::Pin` when a pin adopts that player
/// (`pin_film_host::promote_the_hover_film_host`): the rungs a hover may never take become available.
///
/// Nothing is re-read or re-armed: the player and the reads already taken are unchanged; only what
/// may be done about them changes. Without this, a pin that adopts a hover's film could never
/// relaunch its player (see `Road`). An already-`Pin` guard or another pid is a no-op (no trace
/// line); a switch traces `audio guard a pin took it over pid {pid}`.
pub(super) fn a_pin_took_it_over(pid: u32) {
    let Ok(mut slot) = GUARD.lock() else {
        return;
    };
    let Some(guard) = slot.as_mut().filter(|guard| guard.pid == pid) else {
        return;
    };
    if guard.road == Road::Hover {
        guard.a_pin_took_it_over();
        note_playback_trace!("audio guard a pin took it over pid {pid}");
    }
}

/// Record that this app just asked the guarded player `pid` for level `level`.
///
/// INVARIANT this keeps: `Guard::volume` is the level last *asked* for, not the launch level,
/// because a hand moves the level while the film plays (see `Verdict::Silent`). `mpv_ipc::set_volume`
/// leaves the decoder alone, so a hand-dragged player at `volume 0` answers track + output + params
/// at `volume 0`: with the launch level still held, a later read would take `Silent` and write the
/// launch level back over the hand. With the record at 0, `verdict(0)` is `Heard`
/// (`video_launch::mpv_launched_without_audio`) and no rung fires; moved to 60, `AskForALevel`
/// asserts 60, not the launch's 40.
///
/// ORDER/CONTRACT: only app write roads call this — `pin_chrome_layout::set_the_pin_players_level`
/// and `pin_playback::adopt_the_hovered_film_in_the_host` — and only after `mpv_ipc::set_volume`
/// landed, matching `PinVolume::playing_at`'s rule (a level no player took is still owed to the
/// next one). `mpv_ipc::set_volume` must NOT call it: `tick`'s `Step::AskForALevel` calls that
/// function while holding the `GUARD` lock, so it would re-lock `GUARD` (deadlock) and record the
/// guard's own write as a hand's.
///
/// No trace line: every read-back already prints `asked` (`a_read_back`), and a drag calls this per
/// pointer move.
pub(super) fn the_level_moved(pid: u32, level: u32) {
    let Ok(mut slot) = GUARD.lock() else {
        return;
    };
    if let Some(guard) = slot.as_mut().filter(|guard| guard.pid == pid) {
        guard.volume = level;
    }
}

/// Clear `GUARD` if it holds `pid`: the player ended (`player_logs` drain EOF, `video_playback`
/// kill, `mpv_resident::finish` for a served hover).
///
/// A guard left standing would let a later probe read a dead or idle player and write audio
/// properties onto it; the next serve or launch re-arms a fresh guard.
pub(super) fn a_player_ended(pid: u32) {
    if let Ok(mut slot) = GUARD.lock() {
        if slot.as_ref().is_some_and(|guard| guard.pid == pid) {
            *slot = None;
        }
    }
}

/// Run one tick of the guard: consume the pending report, take its rung, write/ask/spawn as the rung
/// says, and return the film path when the ladder decided `BeginAgain` and this tick may launch it.
///
/// `may_begin_again` is the loop's answer to whether a player may be begun this tick (a pin picture
/// changing hands is not a launch to do under; caller `event_loop` passes `pin_swap_hold.is_none()`
/// and hands a returned path to `pin_playback::begin_the_pinned_film_again_for_its_sound`).
/// CONTRACT: `BeginAgain` spends `spend.again` and sets `wants_again` even when `may_begin_again` is
/// false; only returning the path waits. Any `Finish` writes one trace line, and a terminal finish
/// clears `GUARD`; `wants_again` keeps the guard alive until a tick that may relaunch.
pub(super) fn tick(may_begin_again: bool) -> Option<PathBuf> {
    let Ok(mut slot) = GUARD.lock() else {
        return None;
    };
    let guard = slot.as_mut()?;

    // INVARIANT: while `wants_again` is set no report is consumed. A report arriving in the gap
    // (e.g. FFmpeg prints the failure line twice) must not become a rung of its own, or with
    // `spend.again` already true it would turn into `GiveUp` before the relaunch tick ran.
    let mut finish = None;
    if !guard.wants_again {
        if let Some(report) = guard.report.take() {
            guard.reads = guard.reads.saturating_add(1);
            let read = the_step_of_a_read(guard, report);
            match read.step {
                // `Step::Nothing` ends the guard: `SessionMuted` keeps its own end word, anything
                // else (including a mismatched report with `verdict: None`) ends as `Heard`. A
                // healthy player is read once and never polled again (see `Finish`).
                Step::Nothing => {
                    finish = Some(if read.verdict == Some(Verdict::SessionMuted) {
                        Finish::SessionMuted
                    } else {
                        Finish::Heard
                    })
                }
                Step::GiveUp => finish = Some(Finish::GaveUp(read.answers)),
                Step::AskAgain => {
                    // INVARIANT: only an `Unanswered` read spends an ask (`spend.asks`); the spare
                    // read the `opening` shape earns is `spend.opening`, set in `the_step_of_a_read`.
                    if read.verdict == Some(Verdict::Unanswered) {
                        guard.spend.asks = guard.spend.asks.saturating_add(1);
                    }
                    note_playback_trace!("audio step ask-again pid {}", guard.pid);
                    spawn_probe(guard.pid);
                }
                Step::AskForATrack => {
                    guard.spend.track = true;
                    let landed = super::mpv_ipc::ask_for_a_track(guard.pid);
                    note_playback_trace!(
                        "audio step ask-for-a-track pid {} landed {}",
                        guard.pid,
                        landed as u8
                    );
                    spawn_probe(guard.pid);
                }
                Step::AskForADevice => {
                    guard.spend.device = true;
                    let landed = super::mpv_ipc::ask_for_an_audio_device(guard.pid);
                    note_playback_trace!(
                        "audio step ask-for-a-device pid {} landed {}",
                        guard.pid,
                        landed as u8
                    );
                    spawn_probe(guard.pid);
                }
                // ORDER: re-assert `Guard::volume` through `mpv_ipc::set_volume` (the one owner; it
                // also asks `aid` back for a player launched audio-off), then clear mpv's own mute
                // with `set_muted(pid, false)`: a level nobody can hear through a mute is not the
                // level asserted again (see `Verdict::Silent`). `&&` short-circuits, so the mute is
                // only cleared when the level write landed.
                Step::AskForALevel => {
                    guard.spend.level = true;
                    let landed = super::mpv_ipc::set_volume(guard.pid, guard.volume)
                        && super::mpv_ipc::set_muted(guard.pid, false);
                    note_playback_trace!(
                        "audio step ask-for-a-level pid {} level {} landed {}",
                        guard.pid,
                        guard.volume,
                        landed as u8
                    );
                    spawn_probe(guard.pid);
                }
                Step::BeginAgain => {
                    guard.spend.again = true;
                    guard.wants_again = true;
                }
            }
        }
    }

    let pid = guard.pid;
    let relaunch = (guard.wants_again && may_begin_again).then(|| guard.path.clone());
    // One end line per finished ladder: `heard`, `session-muted`, or the whole give-up line
    // (`a_give_up`).
    if let Some(finish) = &finish {
        match finish {
            Finish::Heard => note_playback_trace!("audio guard heard pid {pid}"),
            Finish::SessionMuted => note_playback_trace!("audio guard session-muted pid {pid}"),
            Finish::GaveUp(answers) => {
                note_playback_trace!("{}", a_give_up(guard, answers.as_ref()));
            }
        }
    }

    match relaunch {
        Some(path) => {
            // Record the path for the replacement launch: `the_rebirth_of` consumes it and arms the
            // new guard with `SPENT`, so this player's single relaunch is the film's last rung (see
            // `REBIRTH`).
            if let Ok(mut rebirth) = REBIRTH.lock() {
                *rebirth = Some(path.clone());
            }
            note_playback_trace!(
                "audio step begin-again file {}",
                super::pin_trace::path_name(&path)
            );
            *slot = None;
            Some(path)
        }
        None => {
            // Any `Finish` ends the guard; with `finish == None` the guard stays armed.
            if finish.is_some() {
                *slot = None;
            }
            None
        }
    }
}

/// Result of one read: the rung earned, the verdict it was read as, and the answers an ending is
/// written from.
///
/// `verdict` rides beside `step` because `Step::Nothing` has two ends (`Heard` vs `SessionMuted`,
/// see `Finish`); `answers` rides beside it so `GiveUp` can write the read that reached it
/// (`a_give_up`), with `None` for FFmpeg's stream-only answer.
struct AStep {
    step: Step,
    /// Verdict of the read; `None` when the read answered nothing this app can read (FFmpeg Spoke or
    /// mismatched engine/report).
    verdict: Option<Verdict>,
    answers: Option<EngineAnswers>,
}

/// Map one `Report` to an `AStep`; for mpv, traces the read-back and spends `spend.opening` when the
/// opening retry fires; for FFmpeg Spoke, applies `the_step_of_a_signature`.
fn the_step_of_a_read(guard: &mut Guard, report: Report) -> AStep {
    match (guard.engine, report) {
        (Engine::Mpv, Report::Answers { answers, seen }) => {
            // Fold the OS session answer into the player's verdict (fourth road): Heard + muted
            // session => `SessionMuted`; Heard + mute the cure cleared => `Heard` (see
            // `Seen::the_verdict_of`).
            let verdict = seen.the_verdict_of(answers.verdict(guard.volume));
            // Every mpv read writes its read-back, before the step is acted on, so trace and action
            // pair up even when the write the step asks for fails. No schedule produces unlogged
            // reads (see the module note).
            note_playback_trace!(
                "{}",
                a_read_back(guard.pid, guard.reads, guard.volume, &answers, &seen)
            );

            let opening = answers.a_driver_with_no_params();
            let step = the_step(verdict, guard.spend, opening, guard.road);
            // `spend.opening` is spent here, not in `tick`, because `tick` cannot tell this AskAgain
            // (device mid-open) from the Unanswered loop's. An `Unanswered` read that also has the
            // opening shape spends only `asks`: nothing is known about its output because nothing is
            // known about its track.
            if step == Step::AskAgain && verdict == Verdict::NoDevice && opening {
                guard.spend.opening = true;
            }
            AStep {
                step,
                verdict: Some(verdict),
                answers: Some(answers),
            }
        }
        (Engine::Ffplay, Report::Spoke) => {
            note_playback_trace!("audio guard spoke pid {} read {}", guard.pid, guard.reads);
            AStep {
                step: the_step_of_a_signature(guard.spend),
                verdict: None,
                answers: None,
            }
        }
        // Engine/report mismatch (never produced in production: only `a_players_line` makes `Spoke`,
        // only `spawn_probe` makes `Answers`): `Nothing` with `verdict: None`, which `tick` maps to
        // `Finish::Heard`.
        _ => AStep {
            step: Step::Nothing,
            verdict: None,
            answers: None,
        },
    }
}

/// Line for one mpv read-back: `asked` level, the six reported properties, the folded verdict, and
/// the session clause.
///
/// UNIT/words: `asked` is the guard-held app-asked level (`Guard::volume`, not necessarily the
/// launch level); `volume`/`mute` are the player's own reported values. `audio-device` is the device
/// asked for, `current-ao` the driver in use. Absent answers print as `-` (`the_level_word`,
/// `the_flag_word`, `unwrap_or("-")`), as an older build without the property always has.
///
/// The trailing `verdict <word>` and `session ...` clauses (`audio_session::the_session_word`) tell
/// the silences apart on one line: `verdict silent` = player's own `volume 0` / `mute yes`; `verdict
/// session-muted` + `session mixer 1.000 mute yes` (`cure-failed`/`left-alone` suffix appended when
/// a cure was attempted or declined; none for `Cure::Nothing`) = Windows session muted under a
/// player reporting sound; `verdict no-device` = no output opened (or driver named, no params);
/// `verdict unanswered` = no answer. `session mixer 0.000 mute yes left-alone` is the user's own
/// slider, never touched here.
fn a_read_back(pid: u32, read: u8, asked: u32, answers: &EngineAnswers, seen: &Seen) -> String {
    format!(
        "audio read-back pid {pid} read {read} asked {asked} volume {} mute {} aid {} \
         audio-device {} current-ao {} audio-out-params {} verdict {} {}",
        super::playback_trace::the_level_word(answers.volume),
        super::playback_trace::the_flag_word(answers.mute),
        answers.aid.as_deref().unwrap_or("-"),
        answers.audio_device.as_deref().unwrap_or("-"),
        answers.current_ao.as_deref().unwrap_or("-"),
        answers.audio_out_params.as_deref().unwrap_or("-"),
        super::playback_trace::the_verdict_word(seen.the_verdict_of(answers.verdict(asked))),
        super::audio_session::the_session_word(seen),
    )
}

/// Single-line give-up summary: everything known about the player from the last read (the case with
/// no reproducer).
///
/// Fields: pid, engine, road, reads, `form` (launch form word, `video_launch::AudioForm`), `asked`
/// (guard-held level), the six answers (aid, audio-device, current-ao, audio-out-params, volume,
/// mute; each `-` when unanswered), and `verdict` — `answers.verdict(guard.volume)` word, or `spoke`
/// when `answers` is `None`. FFmpeg has no pipe and answers none of the six; its line says form,
/// level and `spoke` (see `AUDIO_FAILURES`).
///
/// Pure over `Guard` + answers rather than the live player, so a test can pin the give-up format.
fn a_give_up(guard: &Guard, answers: Option<&EngineAnswers>) -> String {
    let verdict = match answers {
        Some(answers) => super::playback_trace::the_verdict_word(answers.verdict(guard.volume)),
        None => "spoke",
    };
    let answered = |answer: Option<&str>| answer.unwrap_or("-").to_string();
    format!(
        "audio gave up pid {} engine {} road {} reads {} form {} asked {} aid {} \
         audio-device {} current-ao {} audio-out-params {} volume {} mute {} verdict {verdict}",
        guard.pid,
        guard.engine.word(),
        guard.road.word(),
        guard.reads,
        guard.form,
        guard.volume,
        answered(answers.and_then(|answers| answers.aid.as_deref())),
        answered(answers.and_then(|answers| answers.audio_device.as_deref())),
        answered(answers.and_then(|answers| answers.current_ao.as_deref())),
        answered(answers.and_then(|answers| answers.audio_out_params.as_deref())),
        super::playback_trace::the_level_word(answers.and_then(|answers| answers.volume)),
        super::playback_trace::the_flag_word(answers.and_then(|answers| answers.mute)),
    )
}

/// The ladder's decision table: next `Step` for `verdict` given spent rungs, `opening` shape, `road`.
///
/// Match-arm order matters (top to bottom):
/// - `Heard | SessionMuted` -> `Nothing`; `SessionMuted`'s cure was the session look
///   (`audio_session::look_and_cure`), not a player write, so nothing further is asked.
/// - `Unanswered`: `AskAgain` while `spend.asks < ASKS_OF_A_SILENT_PLAYER`, else `GiveUp`. Nothing
///   was learned about sound, so nothing is written to the player.
/// - `NoTrack`: `AskForATrack` if `!spend.track`, else falls through to the device rung
///   (`AskForADevice` if `!spend.device`): asking for a track it already has would write nothing.
/// - `NoDevice`: `AskAgain` when `opening && !spend.opening` (first read of the mid-open shape; see
///   `EngineAnswers::a_driver_with_no_params`), else `AskForADevice` if `!spend.device`.
/// - `Silent`: `AskForALevel` if `!spend.level`, else `BeginAgain` when `road.relaunches() &&
///   !spend.again`, else `GiveUp`. A silent player already has track + output, so neither of those
///   rungs is tried (see `Verdict::Silent`).
/// - `NoTrack`/`NoDevice` with the device rung spent: `BeginAgain` when `road.relaunches()` and
///   `!spend.again`, else `GiveUp`.
///
/// `aid=no` and a `null` driver are answers (`opening == false`), so their rungs fire on the first
/// read.
fn the_step(verdict: Verdict, spend: Spent, opening: bool, road: Road) -> Step {
    match verdict {
        Verdict::Heard | Verdict::SessionMuted => Step::Nothing,
        Verdict::Unanswered if spend.asks < ASKS_OF_A_SILENT_PLAYER => Step::AskAgain,
        Verdict::Unanswered => Step::GiveUp,
        Verdict::NoTrack if !spend.track => Step::AskForATrack,
        Verdict::NoDevice if opening && !spend.opening => Step::AskAgain,
        Verdict::Silent if !spend.level => Step::AskForALevel,
        Verdict::Silent if road.relaunches() && !spend.again => Step::BeginAgain,
        Verdict::Silent => Step::GiveUp,
        Verdict::NoTrack | Verdict::NoDevice if !spend.device => Step::AskForADevice,
        _ if spend.again || !road.relaunches() => Step::GiveUp,
        _ => Step::BeginAgain,
    }
}

/// FFmpeg ladder: a matched signature is all that is known; one relaunch is all that can be done.
/// `spend.again` -> `GiveUp`, else `BeginAgain`.
///
/// INVARIANT: ignores `road` because FFmpeg guards are only ever armed on `Road::Pin`
/// (`guarded(Ffplay, true, _) == false`); a hover never reaches this function.
fn the_step_of_a_signature(spend: Spent) -> Step {
    if spend.again {
        Step::GiveUp
    } else {
        Step::BeginAgain
    }
}

#[cfg(test)]
mod tests {
    use super::super::audio_session::Cure;
    use super::super::tests::the_room_to_itself;
    use super::*;

    /// A player with a track, an open output and params, unmuted, at `volume`: the shape shared by
    /// `Heard`, `Silent` (volume 0) and, before the session fold, `SessionMuted`, so the reported
    /// `volume` is what tells them apart.
    fn a_player_at(volume: f64) -> EngineAnswers {
        EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(volume),
            mute: Some(false),
        }
    }

    /// Arm the suite's single `GUARD` slot for a test player at the launch level.
    ///
    /// Goes through the slot, not a guard in hand: `the_level_moved` is the only way to move a level
    /// and it acts only on the guard's pid (see `GUARD`). Each test that arms the slot uses a unique
    /// pid so a probe thread of one test cannot report into another's guard.
    fn arm_the_slot(pid: u32, level: u32) {
        let guard = the_guard_a_launch_arms(pid, &a_film(), level, None, Engine::Mpv, Road::Pin);
        if let Ok(mut slot) = GUARD.lock() {
            *slot = Some(guard);
        }
    }

    /// Test film path for path-keyed rules.
    fn a_film() -> PathBuf {
        PathBuf::from("a-film.mkv")
    }

    /// A report with no session found (`Seen::Absent`): the fold leaves the player's own verdict
    /// unchanged (see `Seen::the_verdict_of`).
    fn a_report(answers: EngineAnswers) -> Report {
        Report::Answers {
            answers,
            seen: Box::new(Seen::Absent),
        }
    }

    /// Report with a muted session (`Seen::there(Some(1.0), Some(true), cure)`): the fourth road as a
    /// read sees it.
    fn a_muted_report(answers: EngineAnswers, cure: Cure) -> Report {
        Report::Answers {
            answers,
            seen: Box::new(Seen::there(Some(1.0), Some(true), cure)),
        }
    }

    /// A `Road::Pin`, pid-7 mpv guard at volume 40 for pure one-read rule tests (not the `GUARD`
    /// slot).
    fn a_guard(engine: Engine, spend: Spent) -> Guard {
        Guard {
            pid: 7,
            path: a_film(),
            engine,
            road: Road::Pin,
            volume: 40,
            form: "volume=40 gain=none".to_string(),
            spend,
            report: None,
            wants_again: false,
            reads: 0,
        }
    }

    /// Which launches are watched: any film launched at a level on either road, except volume 0 (the
    /// launch's own audio-off form) and hover FFmpeg (no in-place rung).
    #[test]
    fn every_film_begun_at_a_level_is_watched_and_a_hover_on_ffmpeg_is_not() {
        assert!(
            guarded(Engine::Mpv, false, 40),
            "a pin's film at 40 is the fault"
        );
        assert!(
            guarded(Engine::Mpv, true, 40),
            "a hover's film is watched too: the resident is where a stale audio decision lives \
             longest, and its rungs are the in-place ones"
        );
        assert!(
            !guarded(Engine::Mpv, false, 0) && !guarded(Engine::Mpv, true, 0),
            "a level of nothing is the launch's own form, and its silence is the setting's"
        );
        assert!(
            guarded(Engine::Ffplay, false, 40),
            "a pin's film FFmpeg's player draws is read off its own stream"
        );
        assert!(
            !guarded(Engine::Ffplay, true, 40),
            "a hover on FFmpeg's player is piped and drained for a rung it could never take"
        );
    }

    /// Ladder rungs from the read-back alone: `NoTrack` -> track, `NoDevice` -> device, track asked
    /// but still `NoTrack`/`NoDevice` -> device, both cures spent -> one relaunch (pin), `SPENT` ->
    /// give up.
    #[test]
    fn the_ladder_escalates_on_what_the_player_said() {
        let fresh = Spent::default();
        let pin = Road::Pin;

        assert_eq!(
            the_step(Verdict::Heard, fresh, false, pin),
            Step::Nothing,
            "a film that was heard is left entirely alone"
        );
        assert_eq!(
            the_step(Verdict::NoTrack, fresh, false, pin),
            Step::AskForATrack
        );
        assert_eq!(
            the_step(Verdict::NoDevice, fresh, false, pin),
            Step::AskForADevice,
            "a track is selected and has no output: the track is already the one it wants"
        );

        let track_asked = Spent {
            track: true,
            ..fresh
        };
        assert_eq!(
            the_step(Verdict::NoTrack, track_asked, false, pin),
            Step::AskForADevice,
            "a track asked for and still not selected leaves the device as the next thing to try"
        );
        assert_eq!(
            the_step(Verdict::NoDevice, track_asked, false, pin),
            Step::AskForADevice
        );

        let both_cures = Spent {
            track: true,
            device: true,
            ..fresh
        };
        assert_eq!(
            the_step(Verdict::NoDevice, both_cures, false, pin),
            Step::BeginAgain,
            "both cures spent and no sound: one new player, and it is the last rung"
        );
        assert_eq!(
            the_step(Verdict::NoTrack, both_cures, false, pin),
            Step::BeginAgain
        );

        assert_eq!(
            the_step(Verdict::NoDevice, SPENT, false, pin),
            Step::GiveUp,
            "a player begun in place of one that had its relaunch gets no second one"
        );
    }

    /// `Silent` re-asserts the guard-held level (`AskForALevel`), never track/device (the player
    /// already has both); a pin still silent after the level rung begins one new player, and `SPENT`
    /// gives up. Hover has no relaunch; covered by
    /// `a_hovers_ladder_has_no_rung_that_begins_a_player_again`.
    #[test]
    fn a_silent_player_has_its_level_asserted_and_only_a_pin_begins_one_again() {
        let fresh = Spent::default();

        assert_eq!(
            the_step(Verdict::Silent, fresh, false, Road::Pin),
            Step::AskForALevel,
            "a track and an output are what this player has: the level is the rung"
        );
        assert_eq!(
            the_step(
                Verdict::Silent,
                Spent {
                    level: true,
                    ..fresh
                },
                false,
                Road::Pin
            ),
            Step::BeginAgain,
            "a pin's film that will not come back up is one new player"
        );
        assert_eq!(
            the_step(Verdict::Silent, SPENT, false, Road::Pin),
            Step::GiveUp,
            "and only one: the relaunch is the player's, not the episode's"
        );
    }

    /// Hover ladder: `NoTrack`/`NoDevice`/`Silent` each earn their in-place cure, and once all cures
    /// (or `SPENT`) are spent the result is `GiveUp` — a hover never relaunches.
    #[test]
    fn a_hovers_ladder_has_no_rung_that_begins_a_player_again() {
        let fresh = Spent::default();

        assert_eq!(
            the_step(Verdict::NoTrack, fresh, false, Road::Hover),
            Step::AskForATrack
        );
        assert_eq!(
            the_step(Verdict::NoDevice, fresh, false, Road::Hover),
            Step::AskForADevice
        );
        assert_eq!(
            the_step(Verdict::Silent, fresh, false, Road::Hover),
            Step::AskForALevel
        );

        let cures_spent = Spent {
            track: true,
            device: true,
            level: true,
            ..fresh
        };
        for verdict in [Verdict::NoTrack, Verdict::NoDevice, Verdict::Silent] {
            assert_eq!(
                the_step(verdict, cures_spent, false, Road::Hover),
                Step::GiveUp,
                "{verdict:?} on a hover with every cure spent is a film left as it is: a hover is \
                 the wait the resident exists to save"
            );
            assert_eq!(the_step(verdict, SPENT, false, Road::Hover), Step::GiveUp);
        }
    }

    /// `the_spend_on` rule: a hover launch is always `Spent::default()` even when the record matched
    /// its own path (`SPENT`), so a hover never inherits a pin's relaunch record; `Pin` passes it
    /// through.
    #[test]
    fn a_serve_arms_the_ladder_whole_and_spends_no_pins_record() {
        assert_eq!(
            the_spend_on(Road::Hover, Spent::default()),
            Spent::default(),
            "a hover's serve is every rung of its own, whatever a pin left behind"
        );
        assert_eq!(
            the_spend_on(Road::Hover, SPENT),
            Spent::default(),
            "a spent record standing against this very file is still not the hover's to spend"
        );
        assert_eq!(
            the_spend_on(Road::Pin, SPENT),
            SPENT,
            "and a pin's launch still reads the record it always did"
        );
    }

    /// Arming a guard is the serve reset: `reads == 0`, `wants_again == false`, `spend == default`,
    /// `volume` = launch level — nothing carried from the previous file on that pid.
    #[test]
    fn a_serve_arms_a_ladder_with_no_read_of_the_one_before_it() {
        let guard = the_guard_a_launch_arms(7, &a_film(), 100, None, Engine::Mpv, Road::Hover);

        assert_eq!(guard.reads, 0, "the episode's first read is its first");
        assert!(!guard.wants_again, "no relaunch is waiting for a tick");
        assert_eq!(
            guard.spend,
            Spent::default(),
            "and every rung is this file's own"
        );
        assert_eq!(guard.volume, 100, "the level it was asked for is kept");
    }

    /// A pin adopting a hover's player flips the same guard to `Road::Pin`:
    /// `Guard::a_pin_took_it_over` unlocks the relaunch rung (hover gave `GiveUp` with cures spent;
    /// pin now `BeginAgain`). See `pin_film_host::promote_the_hover_film_host`.
    #[test]
    fn a_player_a_pin_took_over_gets_the_pins_rungs() {
        let mut guard = a_guard(Engine::Mpv, Spent::default());
        guard.road = Road::Hover;

        let spent_on_the_hover = Spent {
            track: true,
            device: true,
            ..Spent::default()
        };
        assert_eq!(
            the_step(Verdict::NoDevice, spent_on_the_hover, false, guard.road),
            Step::GiveUp,
            "a hover with its cures spent leaves the film as it is"
        );

        guard.a_pin_took_it_over();

        assert_eq!(guard.road, Road::Pin);
        assert_eq!(
            the_step(Verdict::NoDevice, spent_on_the_hover, false, guard.road),
            Step::BeginAgain,
            "and the rung a hover may not take is the pin's from the take-over on"
        );
    }

    /// The `opening` shape (`NoDevice`, driver in `current-ao`, no `audio-out-params`) gets one spare
    /// read: first read `AskAgain`, second `AskForADevice`. A captured run saw this shape 548 ms after
    /// launch, which is a player mid-open as much as a lost device. `opening == false` (`null` driver
    /// or no driver) asks for the device on the first read; `NoTrack` with `opening == true` still
    /// takes `AskForATrack` first.
    #[test]
    fn a_driver_named_with_nothing_playing_is_read_once_more_before_the_device_is_asked_for() {
        let fresh = Spent::default();

        assert_eq!(
            the_step(Verdict::NoDevice, fresh, true, Road::Pin),
            Step::AskAgain,
            "one read of that shape is not yet a film that lost its device"
        );
        assert_eq!(
            the_step(
                Verdict::NoDevice,
                Spent {
                    opening: true,
                    ..fresh
                },
                true,
                Road::Pin
            ),
            Step::AskForADevice,
            "a second consecutive read of it is what earns the write"
        );

        assert_eq!(
            the_step(Verdict::NoDevice, fresh, false, Road::Pin),
            Step::AskForADevice,
            "a null driver, or a driver that answered nothing, is a device that failed on the first \
             read"
        );
        assert_eq!(
            the_step(Verdict::NoTrack, fresh, true, Road::Pin),
            Step::AskForATrack,
            "no track outranks the driver's shape: that rung is the launch's own road"
        );
    }

    /// `SessionMuted` asks nothing of the player on any road or spend state (`Step::Nothing`): track,
    /// device and level are already sound; the fix was the session look
    /// (`audio_session::look_and_cure`). Also pins that a refused-cure muted read is traced once as
    /// `verdict session-muted` + `session mixer 1.000 mute yes cure-failed` and spends no rung.
    #[test]
    fn a_session_muted_under_a_sound_player_asks_nothing_of_the_player() {
        assert_eq!(
            the_step(Verdict::SessionMuted, Spent::default(), false, Road::Pin),
            Step::Nothing,
            "a track, a device and a level are what this player has: nothing here is its fault"
        );
        assert_eq!(
            the_step(Verdict::SessionMuted, Spent::default(), false, Road::Hover),
            Step::Nothing
        );
        assert_eq!(
            the_step(Verdict::SessionMuted, SPENT, false, Road::Pin),
            Step::Nothing,
            "and a player begun in place of another is not asked for a rung either"
        );

        // Read through `the_step_of_a_read`: the read-back is written once, no rung is spent, and
        // the verdict is `session-muted` (`tick` maps that to `Finish::SessionMuted`).
        use super::super::playback_trace::{clear_noted, noted_lines};

        let heard = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(100.0),
            mute: Some(false),
        };
        let mut guard = a_guard(Engine::Mpv, Spent::default());
        guard.reads = 2;

        clear_noted();
        let read = the_step_of_a_read(&mut guard, a_muted_report(heard, Cure::Refused));
        assert_eq!(read.step, Step::Nothing);
        let wrote = noted_lines();
        assert_eq!(
            wrote.len(),
            1,
            "the read that found the mute is written: {}",
            wrote.join(" | ")
        );
        assert!(wrote[0].contains("verdict session-muted"));
        assert!(wrote[0].contains("session mixer 1.000 mute yes cure-failed"));
        assert_eq!(
            guard.spend,
            Spent::default(),
            "not one rung is spent on a fault that is not the player's"
        );
    }

    /// `Unanswered` re-asks every `AUDIO_SETTLING` until the player answers anything, capped at
    /// `ASKS_OF_A_SILENT_PLAYER` (60 x 500 ms = 30 s before per-question waits), then `GiveUp`.
    /// `SPENT` gives up at once. Any non-`Unanswered` verdict takes its own rung and leaves
    /// `spend.asks` untouched; an `Unanswered` player is never relaunched.
    #[test]
    fn a_player_that_says_nothing_is_asked_until_it_answers_or_the_cap_is_reached() {
        assert_eq!(
            AUDIO_SETTLING * ASKS_OF_A_SILENT_PLAYER as u32,
            Duration::from_secs(30),
            "sixty waits of one settling each, before the patience each read is offered: a player that \
             has said nothing is given about half a minute to say anything at all"
        );

        let mut spend = Spent::default();
        for ask in 1..=ASKS_OF_A_SILENT_PLAYER {
            assert_eq!(
                the_step(Verdict::Unanswered, spend, false, Road::Pin),
                Step::AskAgain,
                "ask {ask} of a player that has said nothing is one more it is owed"
            );
            spend.asks = spend.asks.saturating_add(1);
        }
        assert_eq!(
            the_step(Verdict::Unanswered, spend, false, Road::Pin),
            Step::GiveUp,
            "and the cap ends it: {ASKS_OF_A_SILENT_PLAYER} asks in, a player that has said nothing is a \
             film nothing here can be done for"
        );
        assert_eq!(
            the_step(Verdict::Unanswered, SPENT, false, Road::Pin),
            Step::GiveUp,
            "and a player begun in place of another is given no look at all"
        );

        // Any non-`Unanswered` verdict stops the asking: it takes the rung it earned, and
        // `spend.asks` is not touched (the count stays 2 here).
        let asked_twice = Spent {
            asks: 2,
            ..Spent::default()
        };
        assert_eq!(
            the_step(Verdict::Heard, asked_twice, false, Road::Pin),
            Step::Nothing
        );
        assert_eq!(
            the_step(Verdict::SessionMuted, asked_twice, false, Road::Pin),
            Step::Nothing
        );
        assert_eq!(
            the_step(Verdict::NoTrack, asked_twice, false, Road::Pin),
            Step::AskForATrack
        );
        assert_eq!(
            the_step(Verdict::NoDevice, asked_twice, false, Road::Pin),
            Step::AskForADevice
        );
        assert_eq!(
            the_step(Verdict::Silent, asked_twice, false, Road::Pin),
            Step::AskForALevel
        );
        assert_eq!(
            asked_twice.asks, 2,
            "and the asks it did not need are still unspent, so a later silence is not the cap's"
        );
    }

    /// `Heard` is the terminal end: `tick(false)` returns `None`, clears `GUARD`, a later `report`
    /// returns false and the run traces `audio guard heard pid 12`. No further read is scheduled.
    #[test]
    fn a_player_that_answered_heard_is_asked_nothing_further() {
        use super::super::playback_trace::{clear_noted, noted_lines};

        let _room = the_room_to_itself();
        arm_the_slot(12, 100);

        clear_noted();
        assert!(report(12, a_report(a_player_at(100.0))));
        assert_eq!(tick(false), None, "a heard film has no rung to take");
        assert_eq!(
            still_watched(12),
            None,
            "and the guard is gone: nothing stands armed to read that player again"
        );
        assert!(
            !report(12, a_report(a_player_at(100.0))),
            "a read that arrives after it has no guard to report to, and is dropped where it lands"
        );
        assert!(
            noted_lines()
                .iter()
                .any(|line| line == "audio guard heard pid 12"),
            "the end of the ladder is the one line it leaves: {:?}",
            noted_lines()
        );
    }

    /// FFmpeg ladder: first signature `BeginAgain`, `spend.again` (or `SPENT`) `GiveUp` — never
    /// twice.
    #[test]
    fn a_signature_begins_the_player_once() {
        let fresh = Spent::default();
        assert_eq!(the_step_of_a_signature(fresh), Step::BeginAgain);
        assert_eq!(
            the_step_of_a_signature(Spent {
                again: true,
                ..fresh
            }),
            Step::GiveUp,
            "never twice, and the replacement is watched with the rung already spent"
        );
        assert_eq!(the_step_of_a_signature(SPENT), Step::GiveUp);
    }

    /// `the_spend_of` path key: `None` or another film -> `Spent::default()`, same path -> `SPENT`.
    /// A record for another film is an ended chain (the pin declined or moved off the film).
    #[test]
    fn a_replacement_is_watched_with_the_last_rung_spent_and_only_for_its_own_film() {
        assert_eq!(the_spend_of(None, &a_film()), Spent::default());
        assert_eq!(the_spend_of(Some(&a_film()), &a_film()), SPENT);
        assert_eq!(
            the_spend_of(Some(Path::new("another-film.mkv")), &a_film()),
            Spent::default(),
            "a relaunch the pin declined is a chain that ended, not a rung of this one"
        );
    }

    /// `names_an_audio_failure` matches only the four `AUDIO_FAILURES` fragments, ASCII
    /// case-insensitively: real ffplay failures (including `Failed to initialize audio filters!` via
    /// the `failed to initialize audio` fragment) match; unrelated warnings do not (a false match
    /// would spend the pin's single relaunch and restart the film).
    #[test]
    fn only_an_audio_devices_failure_is_a_signature() {
        for line in [
            "Could not open audio device: WASAPI can't find requested audio endpoint",
            "Could not open audio device: Device unavailable",
            "Failed to initialize the SDL audio subsystem: No available audio device",
            "Failed to initialize audio filters!",
            "Could not initialize audio resampler",
            // ASCII-lowercased match: an all-caps sentence matches the same fragment.
            "COULD NOT OPEN AUDIO DEVICE",
        ] {
            assert!(
                names_an_audio_failure(line),
                "{line:?} is a device that would not open"
            );
        }

        for line in [
            "Could not open file 'a-film.mkv': No such file or directory",
            "Failed to initialize the video output",
            "Failed to initialize video filters!",
            "Packet corrupt (stream = 0, dts = 1259)",
            "Audio device lost, reopening",
            "audio: no such filter",
            "Could not find codec parameters for stream 1",
            "SDL video driver lost",
            "Warning: corrupt input packet",
        ] {
            assert!(
                !names_an_audio_failure(line),
                "{line:?} is not one of the failures this guard may begin a player for"
            );
        }
    }

    /// Read-back line shape: `asked` level, six reported properties, folded verdict and session
    /// clause, with `-` for every unanswered value. Pins the heard, silent (`volume 0` vs `asked 100`)
    /// and unanswered forms word for word.
    #[test]
    fn a_read_back_is_the_players_own_answers_and_the_verdict_they_come_to() {
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(100.0),
            mute: Some(false),
        };
        assert_eq!(
            a_read_back(7, 1, 100, &answers, &Seen::Absent),
            "audio read-back pid 7 read 1 asked 100 volume 100 mute no aid 1 audio-device auto \
             current-ao wasapi audio-out-params {\"samplerate\":48000} verdict heard session none"
        );

        // Third road (`Verdict::Silent`): player at `volume 0` on `asked 100` prints `verdict
        // silent`.
        let quiet = EngineAnswers {
            volume: Some(0.0),
            ..answers
        };
        assert_eq!(
            a_read_back(7, 2, 100, &quiet, &Seen::Absent),
            "audio read-back pid 7 read 2 asked 100 volume 0 mute no aid 1 audio-device auto \
             current-ao wasapi audio-out-params {\"samplerate\":48000} verdict silent session none"
        );

        let silent = EngineAnswers::default();
        assert_eq!(
            a_read_back(9, 2, 40, &silent, &Seen::Absent),
            "audio read-back pid 9 read 2 asked 40 volume - mute - aid - audio-device - current-ao - \
             audio-out-params - verdict unanswered session none",
            "a player that said nothing is written as nothing said rather than as a guess"
        );
    }

    /// Session fold in the read-back: muted session with refused cure -> `verdict session-muted` +
    /// `session mixer 1.000 mute yes cure-failed`; slider-at-zero mute -> `verdict session-muted` +
    /// `session mixer 0.000 mute yes left-alone`; unmuted cure -> `verdict heard` + `session mixer
    /// 1.000 mute yes cured`. (Player-only `silent` is pinned in the previous test.)
    #[test]
    fn a_read_back_names_which_of_the_four_silences_it_found() {
        let heard = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("wasapi".to_string()),
            audio_out_params: Some(r#"{"samplerate":48000}"#.to_string()),
            volume: Some(100.0),
            mute: Some(false),
        };

        let muted = Seen::there(Some(1.0), Some(true), Cure::Refused);
        assert_eq!(
            a_read_back(23724, 4, 100, &heard, &muted),
            "audio read-back pid 23724 read 4 asked 100 volume 100 mute no aid 1 audio-device auto \
             current-ao wasapi audio-out-params {\"samplerate\":48000} verdict session-muted \
             session mixer 1.000 mute yes cure-failed",
            "the second mute switch: every answer on the player's pipe says the film has its sound"
        );

        let turned_down = Seen::there(Some(0.0), Some(true), Cure::TurnedDown);
        assert_eq!(
            a_read_back(23724, 5, 100, &heard, &turned_down),
            "audio read-back pid 23724 read 5 asked 100 volume 100 mute no aid 1 audio-device auto \
             current-ao wasapi audio-out-params {\"samplerate\":48000} verdict session-muted \
             session mixer 0.000 mute yes left-alone",
            "a hand on the mixer's own slider is written down and not restored"
        );

        // A mute the cure cleared is `Heard`; the line still reports the session state found.
        let cured = Seen::there(Some(1.0), Some(true), Cure::Unmuted);
        assert!(
            a_read_back(23724, 6, 100, &heard, &cured)
                .ends_with("verdict heard session mixer 1.000 mute yes cured"),
            "a mute taken off is heard, and the line still says what it was found at"
        );
    }

    /// Give-up line carries everything known: pid, engine, road, reads, form, asked level, six
    /// answers (`-` where unanswered), verdict. Pins the mpv (`verdict no-device`) and FFmpeg (`verdict
    /// spoke`, all six `-`) shapes exactly.
    #[test]
    fn a_give_up_carries_the_whole_of_what_is_known_about_the_player() {
        let answers = EngineAnswers {
            aid: Some("1".to_string()),
            audio_device: Some("auto".to_string()),
            current_ao: Some("null".to_string()),
            audio_out_params: None,
            volume: Some(40.0),
            mute: Some(false),
        };
        let mut guard = a_guard(Engine::Mpv, SPENT);
        guard.reads = 3;
        assert_eq!(
            a_give_up(&guard, Some(&answers)),
            "audio gave up pid 7 engine mpv road pin reads 3 form volume=40 gain=none asked 40 \
             aid 1 audio-device auto current-ao null audio-out-params - volume 40 mute no verdict \
             no-device",
            "the form the launch gave it, the six properties the player reported and the verdict \
             they come to, on the one line a run without a reproducer is read from"
        );

        // FFmpeg has no pipe: no answers, only the form/level it was handed and `verdict spoke`.
        let mut ffplay = a_guard(Engine::Ffplay, SPENT);
        ffplay.form = "-an".to_string();
        ffplay.reads = 1;
        assert_eq!(
            a_give_up(&ffplay, None),
            "audio gave up pid 7 engine ffplay road pin reads 1 form -an asked 40 aid - \
             audio-device - current-ao - audio-out-params - volume - mute - verdict spoke"
        );
    }

    /// `GiveUp` carries the answers of the read that reached it (`AStep::answers`); FFmpeg's `Spoke`
    /// read has `answers: None` (see `a_give_up`).
    #[test]
    fn the_last_rung_hands_back_the_read_that_reached_it() {
        let mut mpv = a_guard(
            Engine::Mpv,
            Spent {
                asks: ASKS_OF_A_SILENT_PLAYER,
                ..Spent::default()
            },
        );
        let read = the_step_of_a_read(&mut mpv, a_report(EngineAnswers::default()));
        assert_eq!(read.step, Step::GiveUp);
        assert!(
            read.answers.is_some(),
            "an mpv that is given up on hands back the read it was given up on"
        );

        let mut ffplay = a_guard(Engine::Ffplay, SPENT);
        let read = the_step_of_a_read(&mut ffplay, Report::Spoke);
        assert_eq!(read.step, Step::GiveUp);
        assert!(
            read.answers.is_none(),
            "FFmpeg's player answers nothing this app can read, so there is nothing to hand back"
        );
    }

    /// A hand at `volume 0` is not `Silent`: `the_level_moved(7, 0)` makes `verdict(0)` return `Heard`
    /// (`video_launch::mpv_launched_without_audio`), so the `volume 0` read earns `Step::Nothing`,
    /// `tick` writes nothing to the player (`mpv_ipc` noted lines empty) and clears the guard. Without
    /// the level record the level rung would write the launch level back over the hand.
    #[test]
    fn a_level_moved_to_nothing_is_not_a_player_that_was_silenced() {
        use super::super::mpv_ipc::{clear_noted, noted_lines};

        let _room = the_room_to_itself();
        arm_the_slot(7, 40);

        // Hand dragged to the bottom: `volume 0`, track left in place (`mpv_ipc::set_volume`).
        the_level_moved(7, 0);
        assert_eq!(
            still_watched(7),
            Some((0, Engine::Mpv)),
            "the guard stands for the level this app last asked the player for"
        );

        clear_noted();
        assert!(report(7, a_report(a_player_at(0.0))));
        assert_eq!(tick(true), None);
        assert_eq!(
            still_watched(7),
            None,
            "the read is the verdict of a launch that asked for no audio, so there was no rung to take \
             and the ladder ends there rather than reading the player again"
        );
        assert_eq!(
            noted_lines(),
            Vec::<String>::new(),
            "and not one level was written over the hand that put it at nothing"
        );
    }

    /// `AskForALevel` asserts the guard-held level: after `the_level_moved(8, 60)`, a `volume 0` read
    /// writes `set_property volume 60` then `mute false` (in that order), not the launch level 40.
    #[test]
    fn a_level_moved_after_the_launch_is_what_a_silent_player_is_taken_to() {
        use super::super::mpv_ipc::{clear_noted, forget_pipe, noted_lines, remember_pipe};

        let _room = the_room_to_itself();
        arm_the_slot(8, 40);
        remember_pipe(8, "a-guarded-pipe", false);

        the_level_moved(8, 60);
        clear_noted();
        assert!(report(8, a_report(a_player_at(0.0))));
        assert_eq!(tick(false), None);
        assert_eq!(
            noted_lines(),
            vec![
                format!(
                    "{}\n",
                    r#"{"command":["set_property","volume",60],"async":true}"#
                ),
                format!(
                    "{}\n",
                    r#"{"command":["set_property","mute",false],"async":true}"#
                ),
            ],
            "the level the film was moved to, and the player's own mute taken off beside it — not the \
             40 the launch began at"
        );

        forget_pipe(8);
        a_player_ended(8);
    }

    /// `the_level_moved` is pid-scoped: a move on pid 10 leaves the pid-9 guard at 40, and a `volume 0`
    /// read on the held pid still yields `AskForALevel`.
    #[test]
    fn a_level_moved_on_a_player_the_guard_does_not_hold_changes_nothing() {
        let _room = the_room_to_itself();
        arm_the_slot(9, 40);

        the_level_moved(10, 0);
        assert_eq!(
            still_watched(9),
            Some((40, Engine::Mpv)),
            "the guard is armed for 9, so a level moved on 10 is none of its business"
        );
        assert_eq!(
            still_watched(10),
            None,
            "and no guard was made for the player nothing armed"
        );

        let Ok(mut slot) = GUARD.lock() else {
            return;
        };
        let guard = slot
            .as_mut()
            .expect("the guard is still armed for its own pid");
        assert_eq!(
            the_step_of_a_read(guard, a_report(a_player_at(0.0))).step,
            Step::AskForALevel,
            "a silent read on the pid the guard does hold is still the film it was, at the level it \
             was begun at"
        );
        drop(slot);
        a_player_ended(9);
    }

    /// Direct `mpv_ipc::set_volume(11, 30)` (not through `the_level_moved`) and the level rung's own
    /// `set_volume(11, 40)` both leave `Guard::volume` at 40: `mpv_ipc::set_volume` must never call
    /// `the_level_moved`, or `tick`'s lock-holding `AskForALevel` would deadlock/re-feed the record.
    #[test]
    fn the_guards_own_writes_do_not_move_the_level_it_holds() {
        use super::super::mpv_ipc::{forget_pipe, remember_pipe};

        let _room = the_room_to_itself();
        arm_the_slot(11, 40);
        remember_pipe(11, "a-guarded-pipe", false);

        assert!(super::super::mpv_ipc::set_volume(11, 30));
        assert_eq!(
            still_watched(11),
            Some((40, Engine::Mpv)),
            "the level rung's own write is not a level a hand moved"
        );

        assert!(report(11, a_report(a_player_at(0.0))));
        assert_eq!(tick(false), None);
        assert_eq!(
            still_watched(11),
            Some((40, Engine::Mpv)),
            "and a rung taken on a silent read leaves the record where it was"
        );

        forget_pipe(11);
        a_player_ended(11);
    }
}
