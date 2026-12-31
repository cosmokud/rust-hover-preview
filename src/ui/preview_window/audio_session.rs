//! Windows audio-session evidence for a playback pid, plus the guarded-player mute cure.
//!
//! WHY the OS is asked: the player's own answers (`playback_trace`: aid, audio-device, current-ao,
//! audio-out-params, volume, mute) can all say sound while the stream is silent. Captured run: 2 of
//! 18 players had their Windows session muted (`ISimpleAudioVolume`) while mpv reported
//! `volume 94 mute no`; both read `mixer 1.000` and `channels 1.000 1.000`; one silent film's mixer
//! showed the user no session for the player. The OS view is the only evidence that separates the
//! silences the pipe cannot: no session, expired session, muted session, slider at 0, channel at 0,
//! wrong endpoint.
//!
//! One walk (`each_session`) collects, for `pid`:
//! 1. Session presence: every active render endpoint (`eRender`, `DEVICE_STATE_ACTIVE`), every
//!    session matched by `IAudioSessionControl2::GetProcessId` (players here are child processes,
//!    whose sessions carry the child pid). The count is written even when 0 (`found N of M`,
//!    `session none`); on a miss only, `children` counts listed session pids that are direct
//!    children of `pid` (`the_children_among`): the mixer may group a child's session under its
//!    parent, so `children 0` makes `none` mean nothing the player started reached an endpoint.
//! 2. Identity (`Identity`): `GetSessionIdentifier` + `GetSessionInstanceIdentifier` whole (the
//!    keys Windows remembers per-app volume/mute by), the `.exe` tail (`the_executable_named`,
//!    keeps device paths out of the log), and the pid's image path
//!    (`src/app/engine_processes.rs::image_path_of`).
//! 3. State: `Active` / `Inactive` / `Expired` / `Unknown`. An `Expired` session under a player
//!    that believes it opened its device is the prime datum: the OS says the stream is over.
//! 4. Mixer hands: `ISimpleAudioVolume::GetMasterVolume` (share 0.0..=1.0; different scale from
//!    mpv's own percent `volume`, hence the word `mixer`), `GetMute`, and per-channel volumes
//!    (`IChannelAudioVolume`, `Channels`), where a driver-level handover shows up. A stream at
//!    `mixer 1.000` with a channel at 0 is silent while every player answer says sound.
//! 5. Endpoint (`on`, name + id) vs default render endpoint (`default`) read at the top of the
//!    walk: equal pairs = stream on the room's device; different = another device, or the default
//!    was swapped underneath it. mpv's default `--softvol=no` leaves the level it was given outside
//!    the player: `volume` on the engine line is mpv's own property, while `mixer` (session slider)
//!    and `channels` (per-channel volumes) are what the stream actually carries.
//!
//! Missing values are words, never silent gaps: `-` unread, `unknown` state, `refused` interface
//! absent, `none` zero channels, `session refused pid P why W` unmakeable walk (`Refusal::word`).
//!
//! Identity + neighbours for mute-carrier investigation: a `session` line names the player's session
//! beside every other listed session (`Neighbours`, cap `NEIGHBOURS_WRITTEN`, remainder counted as
//! `neighbours W of L`); a `Neighbour` carries pid, image tail, state, mute, slider and `dead` for a
//! session whose process has ended (the likely carrier). Both fields are gathered only when
//! `playback_trace::asked()`; an untraced walk reads neither (`each_session` takes `Option`).
//!
//! Cure (`look_and_cure`, called by `src/ui/preview_window/audio_guard.rs::spawn_probe` on every
//! probe read, traced or not): when `the_warrant` returns `TakeItOff`, writes `SetMute(false, null)`
//! — the only write on this path; no master volume, no per-channel volume, no `IAudioEndpointVolume`.
//! WHY: a muted session at `mixer 1.000` is the fault the run found; a slider at ~0 is the user's
//! hand (`Warrant::LeaveIt` / `Cure::TurnedDown`) and is never restored. Custom preview has its own
//! write path: `apply_custom_preview_volume` -> `custom_mixing_thread` writes `SetMasterVolume` +
//! `SetMute` for its owned PIDs.
//!
//! COM apartments: `look_and_cure` and `watch_the_mixer` take `COINIT_MULTITHREADED` and
//! `CoUninitialize` inside the same call; the long-lived `the_mixing_thread` and `custom_mixing_thread`
//! take it once for their life and exit if refused. Never take one on the preview loop thread: it
//! already holds one for the drawing engines (`src/ui/preview_window/event_loop.rs::run_preview_window`
//! -> `src/readers/pdf_preview.rs::initialize_apartment`).
//!
//! Entry points: `watch_the_mixer` (traced launches only: `playback-mixer` thread, `MIXER_SETTLING`
//! delay, up to `MIXER_WALKS` walks, `the_line`); `ask_the_mixer` (`MIXER_ASK` single slot, last
//! request wins, `mixer-level` thread); `apply_custom_preview_volume`; `look_and_cure` ->
//! `a_cure_line` / `the_session_word`. Without `RHP_PLAYBACK_TRACE` and without a guarded player
//! the module costs one `playback_trace::asked` atomic read.

use once_cell::sync::Lazy;
use std::sync::{Arc, Condvar, Mutex};
use std::time::{Duration, Instant};

use windows::core::{Interface, GUID, PWSTR};
use windows::Win32::Media::Audio::{
    eConsole, eRender, AudioSessionState, AudioSessionStateActive, AudioSessionStateExpired,
    AudioSessionStateInactive, IAudioSessionControl, IAudioSessionControl2,
    IAudioSessionEnumerator, IAudioSessionManager2, IChannelAudioVolume, IMMDevice,
    IMMDeviceEnumerator, ISimpleAudioVolume, MMDeviceEnumerator, DEVICE_STATE_ACTIVE,
};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CoTaskMemFree, CoUninitialize, CLSCTX_ALL,
    COINIT_MULTITHREADED, STGM_READ,
};
use windows::Win32::UI::Shell::PropertiesSystem::PROPERTYKEY;

use super::playback_trace::{self, Verdict};
use super::video_launch::Engine;

/// Delay before the first traced mixer walk (`watch_the_mixer`).
///
/// A session exists only once a stream is activated, which a player does after opening its file, so a
/// walk at launch would report a false `none`. Longer than `playback_trace::ENGINE_SETTING_UP`
/// because the session is created after the output that needs it.
const MIXER_SETTLING: Duration = Duration::from_millis(700);

/// Walk cap and delay between walks for `watch_the_mixer`: 3 walks, 2 waits worst case.
///
/// Walks stop as soon as one finds the player's session; a mixer that still lists nothing gets all 3
/// walks before `session none` is written (a miss is worth being sure about).
const MIXER_WALKS: usize = 3;
const BETWEEN_WALKS: Duration = Duration::from_millis(300);

/// Cap on channel volumes written per session (`the_channels_of` reads `0..min(count, CHANNELS_WRITTEN)`).
///
/// Wider sessions are summarized by `the_channels_word` as `channels … of {count}`: the full count is
/// kept, the extra volumes are not read, and one line stays one line on any machine.
const CHANNELS_WRITTEN: u32 = 8;

/// Cap on neighbours written per line (`the_neighbours_word` prints `neighbours {written} of {listed}`).
///
/// The written ones are the first `NEIGHBOURS_WRITTEN` in walk order; the rest are counted, never
/// dropped silently (`neighbours 8 of 14`), so a mute carrier cannot be hidden by the cap.
const NEIGHBOURS_WRITTEN: usize = 8;

/// Retry window and interval for `the_mixing_thread` when a requested session is not listed yet.
///
/// A session exists only after the player activates its stream (see `MIXER_SETTLING`), so a write
/// requested at spawn can hit nothing. The thread retries `set_the_mixer_level` every
/// `MIXER_ASK_RETRY` until it succeeds, a newer request supersedes it, or `MIXER_ASK_PATIENCE` ends
/// (giving up silently: a player that never made a session is not playing).
const MIXER_ASK_PATIENCE: Duration = Duration::from_millis(2500);
const MIXER_ASK_RETRY: Duration = Duration::from_millis(100);

/// Map app level percent (`0..=100`, clamped at 100) to the WASAPI mixer scale `0.0..=1.0`.
/// UNIT: input percent, output share of full.
pub(super) fn mixer_level(level: u32) -> f32 {
    level.min(100) as f32 / 100.0
}

/// Convert `CustomPreset.volume` (`0..=100`, clamps at 100 via `mixer_level`) to WASAPI
/// `(scalar 0.0..=1.0, mute)`; mute is on only at volume 0.
pub(super) fn custom_preview_volume_params(volume: u32) -> (f32, bool) {
    (mixer_level(volume), volume == 0)
}

#[derive(Clone, Debug)]
struct CustomVolumeRequest {
    pids: Vec<u32>,
    volume: u32,
}

static CUSTOM_MIXER_ASK: Lazy<Arc<(Mutex<Option<CustomVolumeRequest>>, Condvar)>> =
    Lazy::new(|| {
        let slot = Arc::new((Mutex::new(None), Condvar::new()));
        let worker = Arc::clone(&slot);
        let _ = std::thread::Builder::new()
            .name("custom-mixer-level".to_string())
            .spawn(move || custom_mixing_thread(worker));
        slot
    });

/// Queue WASAPI volume + mute for a custom preview's owned PIDs; non-blocking, last request wins.
///
/// Writes one `CUSTOM_MIXER_ASK` slot and wakes the `custom-mixer-level` thread, which applies
/// `SetMasterVolume(scalar)` + `SetMute(volume == 0)` to every listed session whose pid is in `pids`.
/// Empty `pids` is a no-op. Callers: `src/ui/preview_window/custom_preview.rs` at window attach and
/// on the periodic volume poll.
pub(super) fn apply_custom_preview_volume(pids: Vec<u32>, volume: u32) {
    if pids.is_empty() {
        return;
    }
    let (slot, signal) = &**CUSTOM_MIXER_ASK;
    if let Ok(mut waiting) = slot.lock() {
        *waiting = Some(CustomVolumeRequest { pids, volume });
        signal.notify_one();
    }
}

/// Custom-preview mixer thread: takes `COINIT_MULTITHREADED` once for its life and exits if refused.
///
/// Drains the single `CUSTOM_MIXER_ASK` slot and, for a listed session whose pid is in `req.pids`,
/// writes `SetMasterVolume(scalar)` + `SetMute(volume == 0)`; lock poisoning also exits the thread.
fn custom_mixing_thread(slot: Arc<(Mutex<Option<CustomVolumeRequest>>, Condvar)>) {
    // SAFETY: this thread takes its own apartment before any COM call and holds it for its life.
    if unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) }.is_err() {
        return;
    }
    let (waiting, signal) = &*slot;
    loop {
        let req = {
            let mut guard = match waiting.lock() {
                Ok(g) => g,
                Err(_) => return,
            };
            while guard.is_none() {
                guard = match signal.wait(guard) {
                    Ok(g) => g,
                    Err(_) => return,
                };
            }
            guard.take().expect("slot filled")
        };
        let (scalar, mute) = custom_preview_volume_params(req.volume);
        let mut no_neighbours: Option<Neighbours> = None;
        // SAFETY: apartment taken at the top of this thread; `each_session` drops every interface
        // before returning.
        unsafe {
            each_session(
                &mut None,
                0,
                &mut no_neighbours,
                &mut |session_pid, control, _device| {
                    if !req.pids.contains(&session_pid) {
                        return false;
                    }
                    if let Ok(vol) = control.cast::<ISimpleAudioVolume>() {
                        let _ = vol.SetMasterVolume(scalar, std::ptr::null());
                        let _ = vol.SetMute(mute, std::ptr::null());
                    }
                    false // continue walking in case multiple owned PIDs hold sessions
                },
            );
        }
    }
}

/// Pending mixer write: target session `pid` + app level percent (`0..=100`, mapped by `mixer_level`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
struct MixerRequest {
    pid: u32,
    level: u32,
}

/// Single-slot request mailbox for `the_mixing_thread` (mutex + condvar).
///
/// One slot, so the last request wins: a dragged knob produces many requests, and a queue would make
/// the film pass through every intermediate level long after the hand stopped.
struct MixerAsk {
    slot: Arc<(Mutex<Option<MixerRequest>>, Condvar)>,
}

static MIXER_ASK: Lazy<MixerAsk> = Lazy::new(|| {
    let slot = Arc::new((Mutex::new(None), Condvar::new()));
    let worker = Arc::clone(&slot);
    let _ = std::thread::Builder::new()
        .name("mixer-level".to_string())
        .spawn(move || the_mixing_thread(worker));
    MixerAsk { slot }
});

/// Queue app level `level` (`0..=100`) for the Windows mixer session owned by `pid`; non-blocking.
///
/// Never called on the preview loop: the `mixer-level` thread holds its own apartment and the walk
/// blocks on the audio service, so this only leaves the request in `MIXER_ASK` (last wins). `pid == 0`
/// is ignored. Level 0 is a `0.0` slider, never a mute (`set_the_mixer_level`). Callers:
/// `src/ui/preview_window/video_playback.rs`, `audio_engine.rs::start_audio_player`,
/// `ffplay_window.rs`.
pub(super) fn ask_the_mixer(pid: u32, level: u32) {
    if pid == 0 {
        return;
    }

    let (slot, signal) = &*MIXER_ASK.slot;
    if let Ok(mut waiting) = slot.lock() {
        *waiting = Some(MixerRequest { pid, level });
        signal.notify_one();
    }
}

/// The `mixer-level` thread: takes `COINIT_MULTITHREADED` once for its life and exits if refused.
///
/// Never releases the apartment (the thread lives as long as the app; taking one per request would
/// pay for it on every step of a drag). For each request it retries `set_the_mixer_level` every
/// `MIXER_ASK_RETRY` until the write succeeds, a newer request is waiting in the slot, or
/// `MIXER_ASK_PATIENCE` elapses. Lock poisoning also exits the thread.
fn the_mixing_thread(slot: Arc<(Mutex<Option<MixerRequest>>, Condvar)>) {
    // SAFETY: this thread's own apartment, taken before any COM call and held for its life.
    if unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) }.is_err() {
        return;
    }

    let (waiting, signal) = &*slot;
    loop {
        let request = {
            let mut slot = match waiting.lock() {
                Ok(slot) => slot,
                Err(_) => return,
            };
            while slot.is_none() {
                slot = match signal.wait(slot) {
                    Ok(slot) => slot,
                    Err(_) => return,
                };
            }
            // The slot is the last request, so this is the level the hand stopped at.
            slot.take().expect("the slot was just found filled")
        };

        let give_up_at = Instant::now() + MIXER_ASK_PATIENCE;
        loop {
            // A newer request is the one to serve now; this level is already history.
            if waiting.lock().map(|slot| slot.is_some()).unwrap_or(true) {
                break;
            }
            if set_the_mixer_level(request) {
                break;
            }
            if Instant::now() >= give_up_at {
                break;
            }
            std::thread::sleep(MIXER_ASK_RETRY);
        }
    }
}

/// Write `SetMasterVolume(mixer_level(request.level))` on the first session owned by `request.pid`.
///
/// Uses the same `each_session` walk as the probe and guard, so writer and reader cannot disagree
/// about which session is a player's (first match, as `walk_the_mixer` and `look_on_this_apartment`
/// pick). CONTRACT: `true` only if the `ISimpleAudioVolume` cast and `SetMasterVolume` succeeded;
/// `false` means the session is not listed yet or the write failed (`the_mixing_thread` retries up to
/// `MIXER_ASK_PATIENCE`). Touches neither mute nor channels (`the_cure_of` owns `SetMute(false)` for
/// guarded players; `custom_mixing_thread` writes slider + mute for custom-preview PIDs).
fn set_the_mixer_level(request: MixerRequest) -> bool {
    let mut written = false;
    let mut no_neighbours: Option<Neighbours> = None;

    // SAFETY: the caller's thread holds an apartment (the mixing thread's own), and the session
    // found is dropped with the walk.
    unsafe {
        each_session(
            &mut None,
            request.pid,
            &mut no_neighbours,
            &mut |session_pid, control, _device| {
                if session_pid != request.pid {
                    return false;
                }

                written = control.cast::<ISimpleAudioVolume>().is_ok_and(|volume| {
                    volume
                        .SetMasterVolume(mixer_level(request.level), std::ptr::null())
                        .is_ok()
                });
                true
            },
        );
    }

    written
}

/// Spawn the `playback-mixer` thread to walk the mixer for a launched film and write `the_line`.
///
/// Untraced (`!playback_trace::asked()`): no thread, no apartment, no COM, no cost. Callers:
/// `src/ui/preview_window/playback_trace.rs::watch_the_engine` and
/// `src/ui/preview_window/video_playback.rs`. CONTRACT: writes exactly one trace line; an apartment
/// refusal is written as `session refused pid P why apartment default -` and returns.
pub(super) fn watch_the_mixer(pid: u32) {
    if !playback_trace::asked() {
        return;
    }

    let _ = std::thread::Builder::new()
        .name("playback-mixer".to_string())
        .spawn(move || {
            // Apartment taken on this `playback-mixer` thread (`CoInitializeEx` returns an `HRESULT`;
            // S_FALSE = already initialized is not `is_err()`, so only a refused init skips the
            // `CoUninitialize` below). A refusal is written as its own `session refused` line.
            let taken = unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) };
            if taken.is_err() {
                let refused = Probe {
                    refused: Some(Refusal::Apartment),
                    ..Probe::default()
                };
                playback_trace::write(&the_line(pid, &refused));
                return;
            }

            std::thread::sleep(MIXER_SETTLING);

            let mut probe = walk_the_mixer(pid);
            for _ in 1..MIXER_WALKS {
                // ORDER: stop at the first walk that found the player's session; otherwise retry — a
                // walk refused by the audio service (`Enumerator`/`Endpoints`) may succeed once the
                // service comes up with the player. The apartment was taken and checked before this
                // loop (a refusal returned above), and `walk_the_mixer` only reports
                // `Enumerator`/`Endpoints`, so the refusal needs no check here.
                if probe.theirs.is_some() {
                    break;
                }
                std::thread::sleep(BETWEEN_WALKS);
                probe = walk_the_mixer(pid);
            }

            playback_trace::write(&the_line(pid, &probe));

            // SAFETY: this thread's apartment is the one taken at the top of it; every COM interface
            // was dropped inside `walk_the_mixer` before this line.
            unsafe { CoUninitialize() };
        });
}

/// One walk's result for `pid`, built by `walk_the_mixer` and read by `the_line`.
///
/// Holds no COM interface: the walk is over before it is handed on.
#[derive(Default)]
struct Probe {
    /// Sessions enumerated across all active render endpoints, any owner (`Walked::sessions`).
    sessions: usize,
    /// How many of those had `GetProcessId == pid`.
    matching: usize,
    /// Pids of every session whose pid could be read (all owners, walk order); input to
    /// [`the_children_among`] on a miss.
    listed: Vec<u32>,
    /// Direct children of `pid` appearing in `listed`; set only when `matching == 0`
    /// ([`the_children_among`]).
    children: usize,
    /// First matching session's facts; only this one is written while all matches are counted.
    theirs: Option<Theirs>,
    /// Non-player sessions listed beside the player's (`Neighbours`); empty unless the walk passed
    /// `Some` (traced walks only).
    neighbours: Neighbours,
    /// Default render endpoint (`GetDefaultAudioEndpoint(eRender, eConsole)`) read at the top of the
    /// walk; `None` if unavailable. Compared against a session's own `endpoint`.
    default: Option<Endpoint>,
    /// Why the walk stopped: `Enumerator`/`Endpoints` from `each_session`, `Apartment` from
    /// `watch_the_mixer` before any walk.
    refused: Option<Refusal>,
}

/// Facts of one matching session, read by `the_session` from the session interface and its endpoint.
struct Theirs {
    /// `Active` / `Inactive` / `Expired` as reported; `Unknown` when `GetState` fails or is unmapped.
    state: State,
    /// Whole session identity ([`Identity`]); read unconditionally by `the_session` (only
    /// `walk_the_mixer` calls it, and only when traced).
    identity: Identity,
    /// Mixer slider (`ISimpleAudioVolume::GetMasterVolume`) as a share of full `0.0..=1.0`, NOT the
    /// level the player was given; `None` when unread.
    volume: Option<f32>,
    /// Per-channel volumes (`the_channels_of`), where a driver-level handover shows up.
    channels: Channels,
    /// Mixer mute switch (`GetMute`); independent of the player's own `mute`; `None` when unread.
    mute: Option<bool>,
    /// The endpoint the session was listed on (`the_endpoint`).
    endpoint: Endpoint,
}

/// Whole Windows session identity: what the mixer keys per-app remembered volume and mute by.
///
/// The mixer keys a session's slider and mute on `GetSessionIdentifier` + `GetSessionInstanceIdentifier`,
/// not on the executable name: two `mpv.exe` sessions remembered differently differ mid-identifier (a
/// device path or the instance GUID), a difference an `mpv.exe`-only line could never show. Both are
/// written whole beside the pid's real image path, so an identifier can be read against a real file.
/// Nothing here is a write or required: an unread half is `None` (rendered `-`).
#[derive(Default, Clone, PartialEq, Debug)]
pub(super) struct Identity {
    /// `.exe` tail of `session` (`the_executable_named`), or `None` when it names no program.
    identifier: Option<String>,
    /// `IAudioSessionControl2::GetSessionIdentifier` verbatim; `None` if unread.
    session: Option<String>,
    /// `IAudioSessionControl2::GetSessionInstanceIdentifier` verbatim: endpoint + image + instance
    /// GUID.
    instance: Option<String>,
    /// Running image path of the session's pid (`src/app/engine_processes.rs::image_path_of`).
    image: Option<String>,
}

/// One session listed beside the player's own (`Neighbours`).
///
/// WHY `dead` matters: the carrier hypothesis is a session left behind by an ended process, still
/// muted, that a new session inherits from; `the_neighbour_word` writes it `dead` rather than skipping
/// it.
#[derive(Clone, PartialEq, Debug)]
struct Neighbour {
    /// Pid the mixer listed the session under.
    pid: u32,
    /// `.exe` tail of its session identifier (`the_identifier_of`), or `None`.
    identifier: Option<String>,
    /// `Active` / `Inactive` / `Expired`, or `Unknown` when `GetState` fails or is unmapped.
    state: State,
    /// Mixer mute switch for that session (`GetMute`); `None` when unread.
    mute: Option<bool>,
    /// Mixer slider for it, share of full `0.0..=1.0`; `None` when unread.
    volume: Option<f32>,
    /// `Some(true)` = pid absent from the `engine_processes::running` snapshot (process ended, written
    /// `dead`); `Some(false)` = still running; `None` = snapshot unread (`running()` returned `None`).
    gone: Option<bool>,
}

/// Non-player sessions listed beside the player's own, built only when `each_session` gets `Some`
/// (traced walks: `walk_the_mixer`, `look_on_this_apartment`).
///
/// A mute carrier must be visible on the same line as the victim: `found 1 of 3` says nothing about
/// who the others were. Untraced walks read none of this.
#[derive(Default, Clone, PartialEq, Debug)]
pub(super) struct Neighbours {
    /// Every non-player session listed, however many (the cap applies only to `written`).
    listed: usize,
    /// First [`NEIGHBOURS_WRITTEN`] neighbours, in walk order.
    written: Vec<Neighbour>,
}

/// Per-channel session volumes (`the_channels_of`), where a driver-level handover moves the level.
///
/// WHY separate from the session slider: mpv's default `--softvol=no` means the level it was given is
/// not applied inside the player; neither mpv's `volume` nor the mixer slider is the per-stream value,
/// and a full slider with one channel at nothing is a silent film every other answer calls sound.
/// `refused` is a word of its own so an unread interface can never be mistaken for a stream at nothing.
enum Channels {
    /// One share of full per channel read (`0..min(count, CHANNELS_WRITTEN)`); `None` for a channel the
    /// mixer would not answer for. `count` is the full reported count and may exceed `volumes.len()`.
    Read {
        volumes: Vec<Option<f32>>,
        count: u32,
    },
    /// `IChannelAudioVolume` cast failed or `GetChannelCount` failed: per-stream level unread.
    Refused,
}

/// One endpoint as a line names it: `name` = `PKEY_DEVICE_FRIENDLY_NAME` (`the_name_of`), `id` =
/// `IMMDevice::GetId` (`the_id_of`, the id the mixer keys sessions on).
#[derive(Default)]
struct Endpoint {
    name: Option<String>,
    id: Option<String>,
}

/// Session state as this app reads it (`State::of`).
///
/// Own enum rather than the crate's `AudioSessionState` so tests can name `Expired` without building
/// a COM type.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum State {
    Active,
    Inactive,
    Expired,
    Unknown,
}

impl State {
    /// Map the OS state value; anything unrecognized -> `Unknown`.
    fn of(state: AudioSessionState) -> Self {
        if state == AudioSessionStateActive {
            Self::Active
        } else if state == AudioSessionStateInactive {
            Self::Inactive
        } else if state == AudioSessionStateExpired {
            Self::Expired
        } else {
            Self::Unknown
        }
    }
}

/// Why a walk could not be made; written down rather than passed over as `session none` (a silent
/// failure would read as a machine with no session, a different finding).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Refusal {
    /// `CoInitializeEx` failed on the probing thread; no COM call was made.
    Apartment,
    /// `CoCreateInstance(MMDeviceEnumerator)` failed.
    Enumerator,
    /// `EnumAudioEndpoints(eRender, DEVICE_STATE_ACTIVE)` failed.
    Endpoints,
}

impl Refusal {
    /// Line word for a refusal: `apartment` / `enumerator` / `endpoints`.
    fn word(self) -> &'static str {
        match self {
            Self::Apartment => "apartment",
            Self::Enumerator => "enumerator",
            Self::Endpoints => "endpoints",
        }
    }
}

/// Slider threshold below which a muted session is a user's hand, not a fault to cure.
///
/// A session muted with its slider at (near) nothing is a deliberate setting in Windows' mixer; the
/// mute beside it belongs to that setting. `the_mixer_word` prints three decimals, so anything below
/// `A_SLIDER_UP` renders `0.000`; `the_warrant` returns `Warrant::LeaveIt` there. UNIT: share 0.0..=1.0.
const A_SLIDER_UP: f32 = 0.0005;

/// What a muted session warrants (`the_warrant`): pure function of slider, mute switch, launch level
/// and engine, so the write rule is testable with no mixer on the machine.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Warrant {
    /// No write: mute is not `Some(true)`, or `launched_without_audio(engine, asked)` (mpv at level 0
    /// gets `--aid=no`: a silence the launch chose is not a fault to heal).
    Nothing,
    /// Mute on, slider up or unread: the fault the captured run proved; `the_cure_of` writes
    /// `SetMute(false)`.
    TakeItOff,
    /// Mute on with slider below [`A_SLIDER_UP`]: a hand, recorded and left (`Cure::TurnedDown`).
    LeaveIt,
}

/// Outcome of `the_cure_of` on one session; `word()` supplies the read-back clause suffix.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Cure {
    /// No write warranted (`Warrant::Nothing`), or the session's volume interface was unavailable.
    Nothing,
    /// Mute on and `SetMute(false)` succeeded (`Warrant::TakeItOff`).
    Unmuted,
    /// `SetMute(false)` failed (write refused or session gone); written down, not swallowed, since the
    /// film is still silent.
    Refused,
    /// Mute on with slider down (`Warrant::LeaveIt`): recorded and left untouched.
    TurnedDown,
}

impl Cure {
    /// Clause suffix in `the_session_word`: `cured` / `cure-failed` / `left-alone`; "" for `Nothing`.
    fn word(self) -> &'static str {
        match self {
            Self::Nothing => "",
            Self::Unmuted => "cured",
            Self::Refused => "cure-failed",
            Self::TurnedDown => "left-alone",
        }
    }
}

/// Outcome of one guarded-player look (`look_and_cure` -> `look_on_this_apartment`).
///
/// Not `Copy`: `identity` and `neighbours` hold `String`s and a `Vec`, and the look is moved into
/// `audio_guard`'s report.
#[derive(Clone, PartialEq, Debug)]
pub(super) enum Seen {
    /// Walk ran, no session for this pid on any active render endpoint.
    Absent,
    /// Walk could not be made (`Refusal`); distinct from `Absent`.
    Refused(Refusal),
    /// Found a session of `pid`: mixer slider, mute switch, cure, and (traced only) identity +
    /// neighbours.
    There {
        mixer: Option<f32>,
        mute: Option<bool>,
        cure: Cure,
        /// Whole session identity; read only when `playback_trace::asked()`, else
        /// `Identity::default()` (see [`Identity`]).
        identity: Identity,
        /// Sessions listed beside this one; filled only when traced, else `Neighbours::default()` (see
        /// [`Neighbours`]).
        neighbours: Neighbours,
    },
}

impl Seen {
    /// Build `There` with empty identity/neighbours; `look_on_this_apartment` fills them through
    /// `with_identity_and_neighbours`.
    pub(super) fn there(mixer: Option<f32>, mute: Option<bool>, cure: Cure) -> Self {
        Self::There {
            mixer,
            mute,
            cure,
            identity: Identity::default(),
            neighbours: Neighbours::default(),
        }
    }

    /// Attach identity + neighbours gathered at the end of the walk; no-op unless `self` is `There`.
    /// WHY attached late: the neighbour list is still being filled while `look` runs.
    fn with_identity_and_neighbours(mut self, identity: Identity, neighbours: Neighbours) -> Self {
        if let Self::There {
            identity: theirs,
            neighbours: beside,
            ..
        } = &mut self
        {
            *theirs = identity;
            *beside = neighbours;
        }

        self
    }

    /// Fold the OS session answer into the player's verdict (`Verdict`); the fourth silent-film road.
    ///
    /// CONTRACT: any `engine != Verdict::Heard` passes through unchanged (`NoTrack` / `NoDevice` /
    /// `Silent` are the ladder's road; a session cannot soften one). For `Heard`: `There { mute:
    /// Some(true), cure != Cure::Unmuted }` -> `Verdict::SessionMuted` (muted and still muted, or left
    /// alone, or cure failed); `Cure::Unmuted` stays `Heard` (the write fixed the film). `Absent`,
    /// `Refused` and `mute: None` leave `Heard` unchanged, the same rule `EngineAnswers::an_output_opened`
    /// keeps for an unknown.
    pub(super) fn the_verdict_of(&self, engine: Verdict) -> Verdict {
        if engine != Verdict::Heard {
            return engine;
        }

        match self {
            Self::There {
                mute: Some(true),
                cure,
                ..
            } if *cure != Cure::Unmuted => Verdict::SessionMuted,
            _ => engine,
        }
    }
}

/// What a session's mute switch warrants, given the launch that began the player.
///
/// CONTRACT: `Nothing` when `launched_without_audio(engine, asked)` (only mpv at level 0 gets no track,
/// `--aid=no`: no session of this app's making to have muted; ffplay keeps its track at every level and
/// is turned down at the mixer, so its mute still warrants) or `mute != Some(true)` (unread mute is not
/// a mute). `LeaveIt` when `mixer < A_SLIDER_UP` (user hand). Otherwise `TakeItOff`, including
/// `mixer == None` (an unread slider is not the hand's `0.000`).
fn the_warrant(mixer: Option<f32>, mute: Option<bool>, asked: u32, engine: Engine) -> Warrant {
    if super::video_launch::launched_without_audio(engine, asked) || mute != Some(true) {
        return Warrant::Nothing;
    }

    if mixer.is_some_and(|mixer| mixer < A_SLIDER_UP) {
        return Warrant::LeaveIt;
    }

    Warrant::TakeItOff
}

/// Windows property key for an endpoint's user-visible name (`PKEY_Device_FriendlyName`).
///
/// The `windows` crate binds it only under feature `Win32_Devices_FunctionDiscovery`, which this app
/// does not enable, so it is restated from the canonical fmtid/pid — same pattern as the shell listing
/// columns in `src/shell/explorer_hook/view_sort.rs::PKEY_ITEM_NAME_DISPLAY`.
const PKEY_DEVICE_FRIENDLY_NAME: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0xa45c254e_df1c_4efd_8020_67d146a850e0),
    pid: 14,
};

/// Walk every active render endpoint and hand each session's `(pid, control, device)` to `look`.
///
/// One enumeration shared by probe (`walk_the_mixer`) and guard (`look_on_this_apartment`), so both
/// find the same sessions in the same order. Every endpoint is walked, not only the default, so a
/// stream on a device nobody listens to is visible. `*default` is filled with
/// `GetDefaultAudioEndpoint(eRender, eConsole)` (mapped by `the_endpoint`) before enumeration, `None`
/// if unavailable, so a line compares the session endpoint against the room's device at that instant.
///
/// `look` returns `true` to end the walk immediately; a tracing look keeps returning `false` so
/// `neighbours` is complete. Returns `Walked { sessions, refused }` for all owners.
///
/// `neighbours == Some` (traced walks only): every non-player session is counted in `listed` and the
/// first [`NEIGHBOURS_WRITTEN`] are read via `the_neighbour`; `None` reads no process snapshot and no
/// neighbour fields. Sessions whose `IAudioSessionControl2` cast or `GetProcessId` fails are counted
/// in `sessions` but never handed to `look` (so never in `listed` or `neighbours`).
///
/// SAFETY: the caller's thread must hold a COM apartment, and nothing `look` keeps may outlive the
/// call — every interface created here is dropped before return.
unsafe fn each_session(
    default: &mut Option<Endpoint>,
    pid: u32,
    neighbours: &mut Option<Neighbours>,
    look: &mut dyn FnMut(u32, &IAudioSessionControl, &IMMDevice) -> bool,
) -> Walked {
    let mut walked = Walked::default();

    let enumerator: IMMDeviceEnumerator =
        match CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL) {
            Ok(enumerator) => enumerator,
            Err(_) => {
                walked.refused = Some(Refusal::Enumerator);
                return walked;
            }
        };

    *default = enumerator
        .GetDefaultAudioEndpoint(eRender, eConsole)
        .map(|device| the_endpoint(&device))
        .ok();

    let endpoints = match enumerator.EnumAudioEndpoints(eRender, DEVICE_STATE_ACTIVE) {
        Ok(endpoints) => endpoints,
        Err(_) => {
            walked.refused = Some(Refusal::Endpoints);
            return walked;
        }
    };

    let count = endpoints.GetCount().unwrap_or(0);

    // ORDER: one `engine_processes::running()` snapshot per walk, and only when `neighbours` is `Some`
    // (traced); it runs after the endpoint list so a walk refused at Enumerator/Endpoints pays nothing.
    // WHY snapshot, not OpenProcess per session: pids this app may not open still appear in the
    // ToolHelp snapshot, so a missing pid means the process ended (`src/app/engine_processes.rs::running`).
    let live = if neighbours.is_some() {
        super::engine_processes::running()
    } else {
        None
    };

    for index in 0..count {
        let Ok(device) = endpoints.Item(index) else {
            continue;
        };
        let Ok(sessions) = the_sessions_of(&device) else {
            continue;
        };
        let listed = sessions.GetCount().unwrap_or(0);

        for at in 0..listed {
            let Ok(control) = sessions.GetSession(at) else {
                continue;
            };
            walked.sessions += 1;

            // Match key: `IAudioSessionControl2::GetProcessId` (the identifier half is
            // `the_executable_named`). Read for EVERY session, not only matches: a miss needs the pid
            // for `the_children_among`, and `neighbours` needs non-player pids too. Sessions failing
            // this cast or `GetProcessId` are skipped before `look` (still counted in `sessions`).
            let Ok(theirs) = control.cast::<IAudioSessionControl2>() else {
                continue;
            };
            let Ok(session_pid) = theirs.GetProcessId() else {
                continue;
            };

            // Non-player sessions only, recorded before `look` is called so a `look` that stops the
            // walk cannot drop the current session's neighbour entry; only the first
            // `NEIGHBOURS_WRITTEN` are read via `the_neighbour`, `gone` from the `live` snapshot.
            if session_pid != pid {
                if let Some(neighbours) = neighbours.as_mut() {
                    let gone = live.as_deref().map(|live| !live.contains(&session_pid));
                    if neighbours.written.len() < NEIGHBOURS_WRITTEN {
                        neighbours
                            .written
                            .push(the_neighbour(&control, session_pid, gone));
                    }
                    neighbours.listed += 1;
                }
            }

            if look(session_pid, &control, &device) {
                return walked;
            }
        }
    }

    walked
}

/// What `each_session` returned: sessions enumerated across all owners, and the refusal that stopped
/// the walk.
#[derive(Default)]
struct Walked {
    /// Sessions whose `GetSession(at)` succeeded, all owners.
    sessions: usize,
    /// `Enumerator` or `Endpoints` (never `Apartment`; see `Refusal`).
    refused: Option<Refusal>,
}

/// Walk every active render endpoint for `pid` and return the `Probe` for `the_line`.
///
/// Read-only: the probe never writes to a session. Module writes live elsewhere — `the_cure_of`
/// (`SetMute(false)` on a guarded player's session), `set_the_mixer_level` (`SetMasterVolume` for the
/// app level on `the_mixing_thread`) and `custom_mixing_thread` (`SetMasterVolume` + `SetMute` for
/// custom-preview PIDs). `neighbours` gathered only when `playback_trace::asked()`; `children` only on
/// a miss.
fn walk_the_mixer(pid: u32) -> Probe {
    let mut probe = Probe::default();
    // Neighbours only where a line will name them (`playback_trace::asked()`); untraced passes None.
    let mut neighbours = playback_trace::asked().then(Neighbours::default);

    // SAFETY: every interface the walk holds is made and dropped inside `each_session`; the calling
    // thread holds an apartment (`watch_the_mixer` takes its own). Nothing here writes to a session.
    unsafe {
        let walked = each_session(
            &mut probe.default,
            pid,
            &mut neighbours,
            &mut |session_pid, control, device| {
                probe.listed.push(session_pid);

                if session_pid != pid {
                    return false;
                }

                probe.matching += 1;
                if probe.theirs.is_none() {
                    probe.theirs = Some(the_session(control, device, session_pid));
                }

                // INVARIANT: every session of this pid is counted (`matching`), but only the first
                // match's facts are read into `theirs`; the closure returns false so the walk runs on.
                false
            },
        );
        probe.sessions = walked.sessions;
        probe.refused = walked.refused;
    }

    probe.neighbours = neighbours.unwrap_or_default();

    // `children` is filled only on a miss (`matching == 0`): a match already answers what the count
    // is for (`the_children_among`).
    if probe.matching == 0 {
        probe.children = the_children_among(&probe.listed, pid);
    }

    probe
}

/// Look at the Windows audio session for one guarded player, and un-mute it where `the_warrant` says
/// the mute is this app's fault.
///
/// Caller: `src/ui/preview_window/audio_guard.rs::spawn_probe` only, once per probe read, on the
/// `audio-guard` thread straight after `playback_trace::ask_the_engine` — no schedule of its own.
/// Runs whether or not `RHP_PLAYBACK_TRACE` is set: an untraced look still cures; a traced look also
/// reads `Identity` and `Neighbours` for the line (`a_cure_line`), with the same writes either way.
///
/// ORDER: takes `COINIT_MULTITHREADED` on the calling thread, walks, `CoUninitialize`s before
/// returning. Guard probe thread only — never the preview loop thread, which already holds its own
/// apartment for the drawing engines (`src/ui/preview_window/event_loop.rs::run_preview_window` ->
/// `src/readers/pdf_preview.rs::initialize_apartment`). No COM interface outlives the call.
///
/// CONTRACT: `Seen::Absent` = walk ran, no session for `pid`; `Seen::Refused(why)` = walk could not
/// be made. Kept distinct: a silent result would read as a film with no session.
pub(super) fn look_and_cure(pid: u32, asked: u32, engine: Engine) -> Seen {
    // SAFETY: apartment taken here and returned before this fn exits, whatever the walk found;
    // `CoInitializeEx` yields an `HRESULT` (S_FALSE = already initialized is not `is_err()`), so only
    // a refused init skips the `CoUninitialize`.
    let taken = unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) };
    if taken.is_err() {
        return Seen::Refused(Refusal::Apartment);
    }

    let seen = unsafe { look_on_this_apartment(pid, asked, engine) };

    // SAFETY: the apartment taken at the top of this fn; `Seen` holds no COM interface, so nothing
    // of the walk outlives the call.
    unsafe { CoUninitialize() };
    seen
}

/// The walk and the one write, on an apartment its caller has already taken.
///
/// CONTRACT: `Seen::There` carries `Identity::default()` and empty `Neighbours` unless
/// `playback_trace::asked()` — the untraced look cures but reads neither.
///
/// SAFETY: the calling thread must hold an apartment (`each_session` CoCreates an enumerator); every
/// interface is dropped before this returns.
unsafe fn look_on_this_apartment(pid: u32, asked: u32, engine: Engine) -> Seen {
    let traced = playback_trace::asked();
    let mut found = None;
    let mut identity = Identity::default();
    let mut neighbours = traced.then(Neighbours::default);

    let walked = each_session(
        &mut None,
        pid,
        &mut neighbours,
        &mut |session_pid, control, _device| {
            if session_pid != pid {
                return false;
            }

            // INVARIANT: the first session of this pid is the player's — `walk_the_mixer` and
            // `set_the_mixer_level` pick the same one. Untraced: `true` ends the walk here; traced:
            // `false` keeps going for `Neighbours`.
            if found.is_some() {
                return !traced;
            }

            // Read only traced, and only for the first match (later matches hit the `found.is_some()`
            // return above); grabbed now while the session interface is still in hand.
            if traced {
                identity = the_identity_of(control, session_pid);
            }
            found = Some(the_cure_of(control, asked, engine));

            !traced
        },
    );

    match (found, walked.refused) {
        (Some(seen), _) => {
            seen.with_identity_and_neighbours(identity, neighbours.unwrap_or_default())
        }
        (None, Some(why)) => Seen::Refused(why),
        (None, None) => Seen::Absent,
    }
}

/// Read one session the way the cure does: `ISimpleAudioVolume` slider + mute switch, the `Warrant`
/// they come to, and the `SetMute(false)` write where it says `TakeItOff`.
///
/// CONTRACT: the only write is `SetMute(false, null)` (null event context = no completion
/// notification waited on). NEVER `SetMasterVolume` (owned by `the_mixing_thread` /
/// `custom_mixing_thread`), any `IChannelAudioVolume` setter, or `IAudioEndpointVolume`. WHY: slider
/// and channels are the user's or a driver handover's; the mixer mute switch is the second mute a
/// captured run found on under an mpv reporting `mute no`.
///
/// CONTRACT: `ISimpleAudioVolume` cast failure -> `Seen::there(None, None, Cure::Nothing)` (no write,
/// `mixer - mute -`). `GetMute` failure -> `mute: None` -> `the_warrant` `Nothing` (no write, `mute
/// -`). `GetMasterVolume` failure -> `mixer: None` -> still `TakeItOff` when mute is `true` (an
/// unread slider is not the hand's 0.000; see `the_warrant`), rendered `mixer -`.
///
/// SAFETY: `control` must be a session this thread holds, on an apartment its caller took.
unsafe fn the_cure_of(control: &IAudioSessionControl, asked: u32, engine: Engine) -> Seen {
    let Ok(volume) = control.cast::<ISimpleAudioVolume>() else {
        return Seen::there(None, None, Cure::Nothing);
    };

    let mixer = volume.GetMasterVolume().ok();
    let mute = volume.GetMute().ok().map(|mute| mute.as_bool());
    let cure = match the_warrant(mixer, mute, asked, engine) {
        Warrant::Nothing => Cure::Nothing,
        Warrant::LeaveIt => Cure::TurnedDown,
        Warrant::TakeItOff => match volume.SetMute(false, std::ptr::null()) {
            Ok(()) => Cure::Unmuted,
            Err(_) => Cure::Refused,
        },
    };

    Seen::there(mixer, mute, cure)
}

/// Activate an endpoint's `IAudioSessionManager2` and return its session enumerator.
///
/// SAFETY: `device` must be an endpoint this thread holds; the manager is local and dropped on
/// return — only the enumerator outlives this call.
unsafe fn the_sessions_of(device: &IMMDevice) -> windows::core::Result<IAudioSessionEnumerator> {
    device
        .Activate::<IAudioSessionManager2>(CLSCTX_ALL, None)
        .and_then(|manager| manager.GetSessionEnumerator())
}

/// Read every field of `Theirs` from one session and the endpoint it was listed on.
///
/// CONTRACT: nothing is required — a failed state / slider / mute / channel query becomes
/// `State::Unknown` / `None` / `Channels::Refused` (rendered `unknown` / `-` / `refused`) rather than
/// dropping the session. `identity` is read unconditionally: the only caller, `walk_the_mixer`, runs
/// traced.
///
/// SAFETY: `control` and `device` must be interfaces this thread holds; `ISimpleAudioVolume` and
/// `IChannelAudioVolume` are cast from `control` inside this call and dropped with it.
unsafe fn the_session(control: &IAudioSessionControl, device: &IMMDevice, pid: u32) -> Theirs {
    let volume = control.cast::<ISimpleAudioVolume>().ok();

    Theirs {
        state: control.GetState().map_or(State::Unknown, State::of),
        identity: the_identity_of(control, pid),
        volume: volume
            .as_ref()
            .and_then(|mixer| mixer.GetMasterVolume().ok()),
        channels: the_channels_of(control),
        mute: volume
            .as_ref()
            .and_then(|mixer| mixer.GetMute().ok())
            .map(|mute| mute.as_bool()),
        endpoint: the_endpoint(device),
    }
}

/// Read both session identifiers whole (as Windows returns them), the executable tail of the session
/// identifier, and the running image path of `pid` (see `Identity`).
///
/// CONTRACT: a missing half is `None`; `image` comes from `src/app/engine_processes.rs::image_path_of`
/// (opens and closes its own `PROCESS_QUERY_LIMITED_INFORMATION` handle).
///
/// SAFETY: `control` must be a session this thread holds; each `PWSTR` is copied and freed inside
/// `the_string_of` before this returns.
unsafe fn the_identity_of(control: &IAudioSessionControl, pid: u32) -> Identity {
    let theirs = control.cast::<IAudioSessionControl2>().ok();
    let session = theirs
        .as_ref()
        .and_then(|theirs| the_string_of(|| theirs.GetSessionIdentifier()));
    let instance = theirs
        .as_ref()
        .and_then(|theirs| the_string_of(|| theirs.GetSessionInstanceIdentifier()));

    Identity {
        identifier: session.as_deref().and_then(the_executable_named),
        session,
        instance,
        image: super::engine_processes::image_path_of(pid),
    }
}

/// Read one neighbour session's identifier tail, state, mute and slider; `pid` and `gone` are passed
/// in from `each_session` (see `Neighbour`).
///
/// SAFETY: `control` must be a session this thread holds; `the_identifier_of` copies and frees the
/// identifier; nothing here writes.
unsafe fn the_neighbour(control: &IAudioSessionControl, pid: u32, gone: Option<bool>) -> Neighbour {
    let volume = control.cast::<ISimpleAudioVolume>().ok();

    Neighbour {
        pid,
        identifier: the_identifier_of(control),
        state: control.GetState().map_or(State::Unknown, State::of),
        mute: volume
            .as_ref()
            .and_then(|mixer| mixer.GetMute().ok())
            .map(|mute| mute.as_bool()),
        volume: volume
            .as_ref()
            .and_then(|mixer| mixer.GetMasterVolume().ok()),
        gone,
    }
}

/// The per-channel volumes of one session: `GetChannelCount`, then `GetChannelVolume` for
/// `0..min(count, CHANNELS_WRITTEN)`; `Channels::Read.count` keeps the full reported count.
///
/// WHY via the session object: a stream's own `IAudioClient` lives in the player's process and this
/// app has no handle on it; `IChannelAudioVolume` is what the OS exposes to any session enumerator.
///
/// SAFETY: `control` must be a session this thread holds; both calls are reads (no `Set*` on it is
/// ever called) and the interface is dropped with this call.
unsafe fn the_channels_of(control: &IAudioSessionControl) -> Channels {
    let Ok(channels) = control.cast::<IChannelAudioVolume>() else {
        return Channels::Refused;
    };
    let Ok(count) = channels.GetChannelCount() else {
        return Channels::Refused;
    };

    Channels::Read {
        volumes: (0..count.min(CHANNELS_WRITTEN))
            .map(|index| channels.GetChannelVolume(index).ok())
            .collect(),
        count,
    }
}

/// Count listed session pids whose parent pid is `player` (direct children only).
///
/// WHY: the mixer can group a child process's session under its parent, so a miss on `player`'s pid
/// may still be a session something it spawned made — `children 1` vs `children 0` separates "a child
/// reached an endpoint" from "nothing of the player's did" (see `the_line`).
///
/// XREF: `src/app/engine_processes.rs::children_of` — one `ToolHelp` snapshot, raw
/// `th32ParentProcessID` (no record of children is kept; a reused parent pid counts as a child).
fn the_children_among(listed: &[u32], player: u32) -> usize {
    let children = super::engine_processes::children_of(player);

    listed
        .iter()
        .filter(|session_pid| children.contains(session_pid))
        .count()
}

/// The `.exe` tail of `GetSessionIdentifier`, or `None` where it names no program (see
/// `the_executable_named`).
///
/// SAFETY: `control` must be a session this thread holds; `the_string_of` copies and frees the
/// identifier before this returns.
unsafe fn the_identifier_of(control: &IAudioSessionControl) -> Option<String> {
    let theirs = control.cast::<IAudioSessionControl2>().ok()?;
    let identifier = the_string_of(|| theirs.GetSessionIdentifier())?;

    the_executable_named(&identifier)
}

/// Copy a Windows-allocated string into a `String` and free the block with `CoTaskMemFree`.
///
/// CONTRACT: `None` if `read` fails or the UTF-16 is invalid; a returned block is freed in both
/// outcomes. `read` must return a `PWSTR` from the task allocator (every identifier and endpoint id
/// here does).
///
/// SAFETY: `read` must hand back a task-allocator `PWSTR` this call then owns and frees.
unsafe fn the_string_of(read: impl FnOnce() -> windows::core::Result<PWSTR>) -> Option<String> {
    let raw = read().ok()?;
    let text = raw.to_string().ok();
    CoTaskMemFree(Some(raw.0 as *const _));

    text
}

/// The `.exe` file name a session identifier names, or `None` where it names no program.
///
/// UNIT: session identifier = endpoint id + `|#` + image + `%b{guid}`, e.g.
/// `…|#\Device\HarddiskVolume4\…\mpv.exe%b{…}`. Keeps only the last `\`/`/` segment cut at the first
/// `%`, trimmed, and only when it ends in `.exe` (ASCII case-insensitive; original case returned).
/// WHY: the device path before the image must never reach the log (the log is sent out); same rule
/// as `src/ui/preview_window/pin_trace.rs::path_name`.
///
/// CONTRACT: `None` for machine sounds and grouped sessions with no image (`…|#%b{}`); the line
/// writes `-`.
fn the_executable_named(identifier: &str) -> Option<String> {
    let tail = identifier.rsplit(['\\', '/']).next()?;
    let name = tail.split('%').next().unwrap_or_default().trim();

    if name.to_ascii_lowercase().ends_with(".exe") {
        Some(name.to_string())
    } else {
        None
    }
}

/// Read one endpoint's user-visible name and mixer id.
///
/// SAFETY: `device` must be an endpoint this thread holds; `the_id_of` frees the id `PWSTR`, and the
/// property store + `PROPVARIANT` are locals dropped in `the_name_of`.
unsafe fn the_endpoint(device: &IMMDevice) -> Endpoint {
    Endpoint {
        name: the_name_of(device),
        id: the_id_of(device),
    }
}

/// `PKEY_DEVICE_FRIENDLY_NAME` of an endpoint (what the mixer shows the user), trimmed; empty ->
/// `None`.
///
/// SAFETY: `device` must be an endpoint this thread holds; the `IPropertyStore` and its
/// `PROPVARIANT` (cleared on `Drop`) are released before this returns.
unsafe fn the_name_of(device: &IMMDevice) -> Option<String> {
    let store = device.OpenPropertyStore(STGM_READ).ok()?;
    let value = store.GetValue(&PKEY_DEVICE_FRIENDLY_NAME).ok()?;
    let name = value.to_string();
    let name = name.trim();

    if name.is_empty() {
        None
    } else {
        Some(name.to_string())
    }
}

/// The id the mixer keys an endpoint's sessions on: the locale-independent half of the pair.
///
/// SAFETY: `device` must be an endpoint this thread holds; `GetId` allocates the `PWSTR` in the task
/// allocator and this fn frees it with `CoTaskMemFree` after copying it out.
unsafe fn the_id_of(device: &IMMDevice) -> Option<String> {
    let raw = device.GetId().ok()?;
    let id = raw.to_string().ok();
    CoTaskMemFree(Some(raw.0 as *const _));
    id
}

/// The word a session's state is written as (`expired` is the datum this probe was built for).
fn the_state_word(state: State) -> &'static str {
    match state {
        State::Active => "active",
        State::Inactive => "inactive",
        State::Expired => "expired",
        State::Unknown => "unknown",
    }
}

/// The mixer's slider as a share of full to three decimals, or `-` when unread.
///
/// UNIT: share 0.0..=1.0, never percent — the engine line's `volume` is mpv's own percent, so
/// `0.000` here is not `volume 0`, nor `1.000` a `volume 100`.
fn the_mixer_word(volume: Option<f32>) -> String {
    volume.map_or_else(|| "-".to_string(), |volume| format!("{volume:.3}"))
}

/// Quote a `Some` value as `"…"` (inner `"` mapped to `'` so it cannot end the field); `None` -> `-`.
///
/// WHY not `{:?}`: Debug escapes every `\` of the identity / image paths, which must stay readable.
fn the_quoted(value: Option<&str>) -> String {
    match value {
        Some(value) => format!("\"{}\"", value.replace('"', "'")),
        None => "-".to_string(),
    }
}

/// The whole identity word: `session-id "…" instance-id "…" image "…"` (see `Identity`,
/// `the_quoted`), written after the `identifier` tail on every session-bearing line.
///
/// WHY: the tail `identifier mpv.exe` stays for greps; the two full identifiers are what the mixer
/// keys remembered per-app volume and mute by, so same-exe sessions remembered differently differ
/// inside them.
fn the_identity_word(identity: &Identity) -> String {
    format!(
        "session-id {} instance-id {} image {}",
        the_quoted(identity.session.as_deref()),
        the_quoted(identity.instance.as_deref()),
        the_quoted(identity.image.as_deref()),
    )
}

/// One neighbour as `[pid image state mute {flag} slider]`, plus `dead` when its process has ended
/// (`gone == Some(true)`), nothing when alive (`Some(false)`), `-` when the process list was unread
/// (see `Neighbour`).
///
/// WHY `dead`: a session left behind by an ended process with its mute still on is the carrier this
/// list exists to catch.
fn the_neighbour_word(neighbour: &Neighbour) -> String {
    let mut fields = vec![
        neighbour.pid.to_string(),
        neighbour.identifier.as_deref().unwrap_or("-").to_string(),
        the_state_word(neighbour.state).to_string(),
        format!("mute {}", playback_trace::the_flag_word(neighbour.mute)),
        the_mixer_word(neighbour.volume),
    ];
    match neighbour.gone {
        Some(true) => fields.push("dead".to_string()),
        Some(false) => {}
        None => fields.push("-".to_string()),
    }

    format!("[{}]", fields.join(" "))
}

/// The neighbours word: `neighbours {written} of {listed}`, then each written neighbour as
/// `[pid image state mute flag slider]` (see `the_neighbour_word`).
///
/// CONTRACT: `written.len() == min(listed, NEIGHBOURS_WRITTEN)` as built by `each_session`; the
/// elision is always stated (`8 of 14`), so the list never reads as the whole machine.
/// `neighbours 0 of 0` = player alone on every endpoint.
fn the_neighbours_word(neighbours: &Neighbours) -> String {
    let written = neighbours
        .written
        .iter()
        .map(the_neighbour_word)
        .collect::<Vec<_>>()
        .join(" ");
    let counted = format!(
        "neighbours {} of {}",
        neighbours.written.len(),
        neighbours.listed
    );

    if written.is_empty() {
        counted
    } else {
        format!("{counted} {written}")
    }
}

/// `<identity word> <neighbours word>` — the two trailing fields every session-bearing line carries
/// (probe line via `the_line`, cure lines via `a_cure_line`), so a victim, a cured session and a
/// clean film compare field for field in one run.
fn the_identity_and_neighbours(identity: &Identity, neighbours: &Neighbours) -> String {
    format!(
        "{} {}",
        the_identity_word(identity),
        the_neighbours_word(neighbours)
    )
}

/// The channels word: `refused` (`Channels::Refused`), `none` (zero channels), else each channel's
/// slider (`-` for one the mixer would not answer) space-joined, plus ` of {count}` when
/// `volumes.len() < count` (see `CHANNELS_WRITTEN`).
///
/// CONTRACT: `refused` != `-` — `refused` means the level was never read at all (a fact about this
/// probe); `-` is one channel the mixer would not answer for.
fn the_channels_word(channels: &Channels) -> String {
    let Channels::Read { volumes, count } = channels else {
        return "refused".to_string();
    };

    if volumes.is_empty() {
        return "none".to_string();
    }

    let mut word = volumes
        .iter()
        .map(|volume| the_mixer_word(*volume))
        .collect::<Vec<_>>()
        .join(" ");
    if volumes.len() < *count as usize {
        word.push_str(&format!(" of {count}"));
    }

    word
}

/// One endpoint as `"<name>" <id>`, or a single `-` when Windows gave neither half.
///
/// CONTRACT: name via `{:?}` (quoted; friendly names like `Speakers (Realtek(R) Audio)` hold spaces
/// and parentheses); id raw, locale-independent, the half a run is compared by. A missing half
/// prints `-`, so a one-half endpoint still prints a pair; an all-missing endpoint shares the `-` a
/// machine with no endpoint gets.
fn the_endpoint_word(endpoint: Option<&Endpoint>) -> String {
    let Some(endpoint) = endpoint else {
        return "-".to_string();
    };

    if endpoint.name.is_none() && endpoint.id.is_none() {
        return "-".to_string();
    }

    let name = match endpoint.name.as_deref() {
        Some(name) => format!("{name:?}"),
        None => "-".to_string(),
    };
    let id = endpoint.id.as_deref().unwrap_or("-");

    format!("{name} {id}")
}

/// The `session ...` clause appended to a guard read-back (`audio_guard::a_read_back`):
/// `session none` | `session unreadable {why}` | `session mixer {mixer} mute {flag}` plus optional
/// ` {cure word}` (`cured` / `cure-failed` / `left-alone`; omitted for `Cure::Nothing`).
///
/// The verdict word says what was found, this clause what it was found in: `verdict session-muted`
/// plus `session mixer 1.000 mute yes` = muted, no write warranted (`Cure::Nothing`, e.g.
/// `launched_without_audio` after the held level moved to 0 on mpv); the same clause with
/// `cure-failed` = `SetMute(false)` refused; `session mixer 0.000 mute yes left-alone` = the user's
/// slider, never touched; `verdict silent` + `session mixer 1.000 mute no` = the player's own
/// `volume 0` / `mute yes`; `verdict no-device` + a clear session = a device that never opened.
///
/// CONTRACT: `Refusal::word()` supplies the three failure words (`apartment` / `enumerator` /
/// `endpoints`); `session none` (mixer answered, player not in it) must never read as
/// `session unreadable <why>` (machine did not answer) — see `Refusal`.
pub(super) fn the_session_word(seen: &Seen) -> String {
    match seen {
        Seen::Absent => "session none".to_string(),
        Seen::Refused(why) => format!("session unreadable {}", why.word()),
        Seen::There {
            mixer, mute, cure, ..
        } => {
            let written = format!(
                "session mixer {} mute {}",
                the_mixer_word(*mixer),
                playback_trace::the_flag_word(*mute),
            );
            let cure = cure.word();
            if cure.is_empty() {
                written
            } else {
                format!("{written} {cure}")
            }
        }
    }
}

/// The trace line a look writes of its own: when it wrote to the mixer, declined a hand's mute
/// (`Cure::TurnedDown`), or could not be made at all (`Seen::Refused`).
///
/// WHY its own line where the read-back already has a clause: a cured session goes back as `Heard`
/// (see `Seen::the_verdict_of`), so the read-back records the film as sound and nothing of the write
/// — this line is the only record of the second mute switch being taken off.
///
/// CONTRACT: `None` for `Seen::Absent` and `Cure::Nothing` (the read-back clause carries a missing
/// session or a clear film; a line per read would be noise, worse for a silent player re-asked up to
/// `audio_guard::ASKS_OF_A_SILENT_PLAYER`). One line per probe read, the read-back's own rate.
/// Formats: `session unmuted pid P mixer X was mute <identity> <neighbours>`;
/// `session unmute failed pid P mixer X mute {flag} <identity> <neighbours>`;
/// `session turned down pid P mixer X mute {flag} left alone <identity> <neighbours>`;
/// `session look refused pid P why {word}`. An untraced look's identity/neighbours are the empty
/// defaults (`-`, `neighbours 0 of 0`), and `note_playback_trace!` drops the line unless `asked()`
/// (or a test).
pub(super) fn a_cure_line(pid: u32, seen: &Seen) -> Option<String> {
    let Seen::There {
        mixer,
        mute,
        cure,
        identity,
        neighbours,
    } = seen
    else {
        return match seen {
            Seen::Absent => None,
            Seen::Refused(why) => {
                Some(format!("session look refused pid {pid} why {}", why.word()))
            }
            Seen::There { .. } => None,
        };
    };

    let mixer = the_mixer_word(*mixer);
    // A cure line carries the same identity and neighbours as the probe line, so a cured session and
    // a clean one compare field for field in one run (see `the_identity_and_neighbours`).
    let beside = the_identity_and_neighbours(identity, neighbours);
    match cure {
        Cure::Nothing => None,
        Cure::Unmuted => Some(format!(
            "session unmuted pid {pid} mixer {mixer} was mute {beside}"
        )),
        Cure::Refused => Some(format!(
            "session unmute failed pid {pid} mixer {mixer} mute {} {beside}",
            playback_trace::the_flag_word(*mute),
        )),
        Cure::TurnedDown => Some(format!(
            "session turned down pid {pid} mixer {mixer} mute {} left alone {beside}",
            playback_trace::the_flag_word(*mute),
        )),
    }
}

/// The probe line for `pid`, built by `watch_the_mixer` from one `Probe`: pure over its arguments
/// and the whole of what a traced walk is read from.
///
/// CONTRACT: three shapes —
/// `session refused pid {pid} why {word} default {endpoint}`;
/// `session none pid {pid} found {matching} of {sessions} children {children} default {endpoint}`;
/// `session {state} pid {pid} found {matching} of {sessions} identifier {tail} mixer {mixer}
/// channels {channels} mute {flag} on {endpoint} default {endpoint} {identity} {neighbours}`.
///
/// `session none` is a finding, not an absence: `found 0 of 3` = mixer answering, three other
/// sessions listed; `found 0 of 0` = nothing to enumerate. `children` is on the miss line only: the
/// mixer can group a child's session under its parent, so `children 1` says something the player
/// started reached an endpoint and `children 0` says nothing of its did (see `the_children_among`).
///
/// `expired` is the datum this line exists for: the OS says the stream ended while the player still
/// believes it is playing — no answer on the player's pipe can say so.
///
/// `mixer` (share 0.0..=1.0) and the engine line's `volume` (mpv percent) are different numbers on
/// different scales: `volume 100 mute no` with `mixer 0.000` or `mute yes` is a silence no mpv read
/// can see. `channels` is the third hand, the one a driver-level handover moves: mpv's default
/// `--softvol=no` leaves the app level to the driver per-stream volume, so a full slider with a
/// channel at nothing is silent while every player answer says sound (see `Channels`).
///
/// `on` is the endpoint the session was listed on; `default` is the default render endpoint read at
/// the top of the walk (`each_session`), written on every shape including refusals and misses. Equal
/// pairs = stream on the room's device; different = landed on another, or the default was swapped
/// under it.
///
/// Trailing `{identity} {neighbours}` (see `the_identity_word`, `the_neighbour_word`) appear on the
/// session line only and only on a traced walk; an unnamed identifier writes `-`; `neighbours 0 of
/// 0` = player alone on every endpoint. A walk that could not be made says `session refused`, never
/// silently `session none`.
fn the_line(pid: u32, probe: &Probe) -> String {
    if let Some(refused) = probe.refused {
        return format!(
            "session refused pid {pid} why {} default {}",
            refused.word(),
            the_endpoint_word(probe.default.as_ref()),
        );
    }

    let found = format!("found {} of {}", probe.matching, probe.sessions);
    let default = the_endpoint_word(probe.default.as_ref());

    let Some(theirs) = probe.theirs.as_ref() else {
        return format!(
            "session none pid {pid} {found} children {} default {default}",
            probe.children,
        );
    };

    format!(
        "session {} pid {pid} {found} identifier {} mixer {} channels {} mute {} on {} default {default} {}",
        the_state_word(theirs.state),
        theirs.identity.identifier.as_deref().unwrap_or("-"),
        the_mixer_word(theirs.volume),
        the_channels_word(&theirs.channels),
        playback_trace::the_flag_word(theirs.mute),
        the_endpoint_word(Some(&theirs.endpoint)),
        the_identity_and_neighbours(&theirs.identity, &probe.neighbours),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Endpoint fixture: name + id.
    fn an_endpoint(name: &str, id: &str) -> Endpoint {
        Endpoint {
            name: Some(name.to_string()),
            id: Some(id.to_string()),
        }
    }

    /// Captured run's output endpoint: user-visible name + locale-independent id.
    fn the_speakers() -> Endpoint {
        an_endpoint(
            "Speakers (Realtek(R) Audio)",
            "{0.0.0.00000000}.{1e4b6c1d-0f2a-4b8b-9c3d-5a6f7e8d9c0b}",
        )
    }

    /// The same machine's other endpoint, where a film can land with nobody listening.
    fn the_headset() -> Endpoint {
        an_endpoint(
            "Headphones (2- USB Audio)",
            "{0.0.0.00000000}.{7c2d9f10-3a4b-4c5d-8e6f-102132435465}",
        )
    }

    /// Stereo stream at full: what a player that opened its device cleanly reports per channel.
    fn stereo() -> Channels {
        Channels::Read {
            volumes: vec![Some(1.0), Some(1.0)],
            count: 2,
        }
    }

    /// Identity fixture: both identifiers whole (same endpoint + image, different instance guid) plus
    /// the running image path.
    fn an_identity(image: &str) -> Identity {
        let keyed = format!(r"\Device\HarddiskVolume4\Program Files\Players\{image}");

        Identity {
            identifier: Some(image.to_string()),
            session: Some(format!(
                "{{0.0.0.00000000}}.{{1e4b6c1d}}|#{keyed}%b{{00000000-0000-0000-0000-000000000000}}"
            )),
            instance: Some(format!(
                "{{0.0.0.00000000}}.{{1e4b6c1d}}|#{keyed}%b{{4c1b8a3e-5d6f-4a7b-8c9d-0e1f2a3b4c5d}}"
            )),
            image: Some(format!(r"C:\Program Files\Players\{image}")),
        }
    }

    /// Neighbour fixture: `pid`, identifier tail, `state`, `mute`, `volume`, and `gone`
    /// (`Some(false)` alive, `Some(true)` ended, `None` process list unread).
    fn a_neighbour(
        pid: u32,
        image: Option<&str>,
        state: State,
        mute: Option<bool>,
        volume: Option<f32>,
        gone: Option<bool>,
    ) -> Neighbour {
        Neighbour {
            pid,
            identifier: image.map(str::to_string),
            state,
            mute,
            volume,
            gone,
        }
    }

    /// Neighbours fixture: a live browser and an ended session still muted (the carrier); `listed: 4`
    /// with 2 written exercises the `2 of 4` elision.
    fn some_neighbours() -> Neighbours {
        Neighbours {
            listed: 4,
            written: vec![
                a_neighbour(
                    880,
                    Some("msedge.exe"),
                    State::Inactive,
                    Some(false),
                    Some(1.0),
                    Some(false),
                ),
                a_neighbour(
                    1204,
                    Some("mpv.exe"),
                    State::Expired,
                    Some(true),
                    Some(0.0),
                    Some(true),
                ),
            ],
        }
    }

    /// Expected `<identity> <neighbours>` suffix shared by the probe-line and cure-line tests.
    fn the_mpv_beside() -> String {
        the_identity_and_neighbours(&an_identity("mpv.exe"), &some_neighbours())
    }

    /// `Probe` fixture of a listed session: `matching: 1` of `3`, full identity, stereo channels,
    /// speakers on both `on` and `default`, `some_neighbours()` beside it.
    fn a_session(state: State, volume: Option<f32>, mute: Option<bool>) -> Probe {
        Probe {
            sessions: 3,
            matching: 1,
            listed: vec![9504, 1, 2],
            theirs: Some(Theirs {
                state,
                identity: an_identity("mpv.exe"),
                volume,
                channels: stereo(),
                mute,
                endpoint: the_speakers(),
            }),
            neighbours: some_neighbours(),
            default: Some(the_speakers()),
            ..Probe::default()
        }
    }

    /// CONTRACT: the full healthy-session line, baseline for every silent-run comparison — field
    /// order, `found 1 of 3`, `on`/`default` both the speakers, then identity and `neighbours 2 of 4`.
    #[test]
    fn a_session_that_is_there_is_written_with_its_state_level_and_both_endpoints() {
        let line = the_line(9504, &a_session(State::Active, Some(0.75), Some(false)));

        assert_eq!(
            line,
            "session active pid 9504 found 1 of 3 identifier mpv.exe mixer 0.750 \
             channels 1.000 1.000 mute no \
             on \"Speakers (Realtek(R) Audio)\" \
             {0.0.0.00000000}.{1e4b6c1d-0f2a-4b8b-9c3d-5a6f7e8d9c0b} \
             default \"Speakers (Realtek(R) Audio)\" \
             {0.0.0.00000000}.{1e4b6c1d-0f2a-4b8b-9c3d-5a6f7e8d9c0b} \
             session-id \"{0.0.0.00000000}.{1e4b6c1d}|#\\Device\\HarddiskVolume4\\Program \
             Files\\Players\\mpv.exe%b{00000000-0000-0000-0000-000000000000}\" \
             instance-id \"{0.0.0.00000000}.{1e4b6c1d}|#\\Device\\HarddiskVolume4\\Program \
             Files\\Players\\mpv.exe%b{4c1b8a3e-5d6f-4a7b-8c9d-0e1f2a3b4c5d}\" \
             image \"C:\\Program Files\\Players\\mpv.exe\" neighbours 2 of 4 \
             [880 msedge.exe inactive mute no 1.000] \
             [1204 mpv.exe expired mute yes 0.000 dead]"
        );
    }

    /// CONTRACT: `the_identity_word` writes both identifiers whole between quotes and ends with the
    /// running image path — never shortened to the `.exe` tail.
    #[test]
    fn a_session_is_written_with_the_whole_identity_windows_keys_it_by() {
        let word = the_identity_word(&an_identity("mpv.exe"));

        assert!(
            word.starts_with(
                r#"session-id "{0.0.0.00000000}.{1e4b6c1d}|#\Device\HarddiskVolume4\Program Files\Players\mpv.exe%b{00000000-0000-0000-0000-000000000000}" "#
            ),
            "the whole identifier, and not the executable at the end of it: {word}"
        );
        assert!(
            word.contains(
                r#"instance-id "{0.0.0.00000000}.{1e4b6c1d}|#\Device\HarddiskVolume4\Program Files\Players\mpv.exe%b{4c1b8a3e-5d6f-4a7b-8c9d-0e1f2a3b4c5d}""#
            ),
            "the instance's own identifier beside it: {word}"
        );
        assert!(
            word.ends_with(r#"image "C:\Program Files\Players\mpv.exe""#),
            "and the image the pid is running, by a path a reader can look at: {word}"
        );

        // An all-`None` `Identity` writes three `-` (session-id, instance-id, image), not a gap.
        assert_eq!(
            the_identity_word(&Identity::default()),
            "session-id - instance-id - image -"
        );
    }

    /// CONTRACT: `the_neighbours_word` writes each neighbour as `[pid image state mute flag slider]`
    /// and appends `dead` only for an ended process; an unread neighbour writes `-` in every gap.
    #[test]
    fn a_neighbour_is_written_with_its_pid_image_state_mute_and_slider() {
        assert_eq!(
            the_neighbours_word(&some_neighbours()),
            "neighbours 2 of 4 [880 msedge.exe inactive mute no 1.000] \
             [1204 mpv.exe expired mute yes 0.000 dead]"
        );

        // Missing image, unknown state, unread mute / slider / process list: every gap is `-`.
        assert_eq!(
            the_neighbour_word(&a_neighbour(7, None, State::Unknown, None, None, None)),
            "[7 - unknown mute - - -]",
            "every gap is a `-`, which can never be read as a session left behind"
        );
    }

    /// CONTRACT: the written count is capped at `NEIGHBOURS_WRITTEN` while the full `listed` count is
    /// shown (`8 of 14`); an empty list is `neighbours 0 of 0`.
    #[test]
    fn a_neighbour_list_that_was_cut_says_how_many_were_left_out() {
        let many = Neighbours {
            listed: 14,
            written: (0..NEIGHBOURS_WRITTEN as u32)
                .map(|at| {
                    a_neighbour(
                        900 + at,
                        Some("mpv.exe"),
                        State::Active,
                        Some(false),
                        Some(1.0),
                        Some(false),
                    )
                })
                .collect(),
        };
        let word = the_neighbours_word(&many);

        assert!(word.starts_with("neighbours 8 of 14 "), "{word}");
        assert_eq!(
            word.matches('[').count(),
            NEIGHBOURS_WRITTEN,
            "and exactly the cap is named, whatever the count beside it: {word}"
        );
        assert_eq!(
            the_neighbours_word(&Neighbours::default()),
            "neighbours 0 of 0"
        );
    }

    /// `State::Expired` with mixer and channels still at 1.0 and mute off: the state word leads the
    /// line, and no mpv answer could produce it.
    #[test]
    fn an_expired_session_says_the_stream_ended_under_a_player_that_still_thinks_it_is_playing() {
        let line = the_line(9504, &a_session(State::Expired, Some(1.0), Some(false)));

        assert!(
            line.starts_with("session expired pid 9504 "),
            "the state is the first thing a line says: {line}"
        );
        assert!(
            line.contains("mixer 1.000 channels 1.000 1.000 mute no"),
            "a session can be expired with the mixer and the stream both still up: {line}"
        );
    }

    /// `the_mixer_word` is a share (0.000 / 0.500 / 1.000), `-` when unread; slider and mute are
    /// written apart from the player's own level.
    #[test]
    fn the_mixers_own_slider_and_mute_are_written_apart_from_the_players_level() {
        assert_eq!(the_mixer_word(Some(0.0)), "0.000");
        assert_eq!(
            the_mixer_word(Some(0.5)),
            "0.500",
            "a share of full, not the percent mpv reports"
        );
        assert_eq!(the_mixer_word(Some(1.0)), "1.000");
        assert_eq!(
            the_mixer_word(None),
            "-",
            "a mixer that would not say is no answer, not a level of nothing"
        );

        let muted = the_line(9504, &a_session(State::Active, Some(0.0), Some(true)));
        assert!(
            muted.contains("mixer 0.000") && muted.contains("mute yes"),
            "the slider and the switch are the mixer's own pair: {muted}"
        );
    }

    /// CONTRACT: `channels` is independent of `mixer` — a full slider over a 0.000 channel and an
    /// unread one (`-`); more channels than `CHANNELS_WRITTEN` adds ` of {count}`; `Channels::Refused`
    /// -> `refused`, zero channels -> `none`.
    #[test]
    fn the_streams_own_channels_are_written_beside_the_mixers_slider() {
        let handed_down = Probe {
            theirs: Some(Theirs {
                state: State::Active,
                identity: an_identity("mpv.exe"),
                volume: Some(1.0),
                channels: Channels::Read {
                    volumes: vec![Some(0.0), None],
                    count: 2,
                },
                mute: Some(false),
                endpoint: the_speakers(),
            }),
            default: Some(the_speakers()),
            ..a_session(State::Active, Some(1.0), Some(false))
        };

        let line = the_line(9504, &handed_down);
        assert!(
            line.contains("mixer 1.000 channels 0.000 -"),
            "a slider at full over a channel at nothing, and a channel that would not answer: {line}"
        );

        // More channels reported than CHANNELS_WRITTEN are named: volumes clamped, count suffix added.
        let wide = Channels::Read {
            volumes: vec![Some(1.0), Some(1.0)],
            count: 12,
        };
        assert_eq!(the_channels_word(&wide), "1.000 1.000 of 12");

        assert_eq!(
            the_channels_word(&Channels::Refused),
            "refused",
            "an interface that would not be had is said so rather than left out"
        );
        assert_eq!(
            the_channels_word(&Channels::Read {
                volumes: Vec::new(),
                count: 0,
            }),
            "none",
            "a session with no channel at all is a word of its own"
        );
    }

    /// CONTRACT: a session on the headset while the default endpoint is the speakers writes two
    /// different `on`/`default` pairs — the inequality the line is read for.
    #[test]
    fn a_session_on_another_endpoint_is_written_beside_the_default_one() {
        let probe = Probe {
            theirs: Some(Theirs {
                state: State::Active,
                identity: an_identity("ffplay.exe"),
                volume: Some(1.0),
                channels: stereo(),
                mute: Some(false),
                endpoint: the_headset(),
            }),
            default: Some(the_speakers()),
            ..a_session(State::Active, Some(1.0), Some(false))
        };

        let line = the_line(9504, &probe);

        assert!(
            line.contains(
                "on \"Headphones (2- USB Audio)\" \
                 {0.0.0.00000000}.{7c2d9f10-3a4b-4c5d-8e6f-102132435465}"
            ),
            "the endpoint it landed on: {line}"
        );
        assert!(
            line.contains(
                "default \"Speakers (Realtek(R) Audio)\" \
                 {0.0.0.00000000}.{1e4b6c1d-0f2a-4b8b-9c3d-5a6f7e8d9c0b}"
            ),
            "beside the one the room is listening through: {line}"
        );
        assert_ne!(
            the_endpoint_word(probe.theirs.as_ref().map(|theirs| &theirs.endpoint)),
            the_endpoint_word(probe.default.as_ref()),
            "the two pairs being different is the whole of what the line is read for"
        );
    }

    /// CONTRACT: no matching session -> `session none ... found 0 of 3 children 0 default <endpoint>`;
    /// nothing enumerated -> `found 0 of 0 ... default -`.
    #[test]
    fn a_player_with_no_session_is_written_as_none_rather_than_left_out() {
        let nobody = Probe {
            sessions: 3,
            matching: 0,
            theirs: None,
            default: Some(the_speakers()),
            ..Probe::default()
        };

        assert_eq!(
            the_line(9504, &nobody),
            "session none pid 9504 found 0 of 3 children 0 default \"Speakers (Realtek(R) Audio)\" \
             {0.0.0.00000000}.{1e4b6c1d-0f2a-4b8b-9c3d-5a6f7e8d9c0b}"
        );

        // Nothing enumerated at all: same sentence, `found 0 of 0`, `default -`.
        let no_endpoint = Probe {
            sessions: 0,
            matching: 0,
            theirs: None,
            default: None,
            ..Probe::default()
        };
        assert_eq!(
            the_line(9504, &no_endpoint),
            "session none pid 9504 found 0 of 0 children 0 default -"
        );
    }

    /// CONTRACT: the miss line carries `children {n}` from `Probe.children` (`found 0 of 3 children 1`).
    #[test]
    fn a_miss_says_whether_a_process_the_player_started_made_a_session() {
        let grouped = Probe {
            sessions: 3,
            matching: 0,
            listed: vec![41, 42, 43],
            children: 1,
            theirs: None,
            default: Some(the_speakers()),
            ..Probe::default()
        };

        assert!(
            the_line(9504, &grouped).contains("found 0 of 3 children 1"),
            "a session a child of the player made is started somewhere, not nowhere: {}",
            the_line(9504, &grouped)
        );
    }

    /// CONTRACT: each `Refusal` has its own word in `session refused pid P why W default D`; a
    /// default endpoint read before the failure is still printed (`Refusal::Endpoints`).
    #[test]
    fn a_walk_that_could_not_be_made_says_which_part_of_it_refused() {
        for (refused, word) in [
            (Refusal::Apartment, "apartment"),
            (Refusal::Enumerator, "enumerator"),
            (Refusal::Endpoints, "endpoints"),
        ] {
            let probe = Probe {
                refused: Some(refused),
                ..Probe::default()
            };
            assert_eq!(
                the_line(9504, &probe),
                format!("session refused pid 9504 why {word} default -"),
                "every refusal has a word of its own"
            );
        }

        // Refusal after the default endpoint was read still prints its pair.
        let half_way = Probe {
            refused: Some(Refusal::Endpoints),
            default: Some(the_speakers()),
            ..Probe::default()
        };
        assert!(the_line(9504, &half_way).contains("default \"Speakers (Realtek(R) Audio)\""));
    }

    /// CONTRACT: `the_executable_named` keeps only the `.exe` tail — `.exe` tested case-insensitively
    /// and original case returned, a bare image accepted, no path or `%b{…}` suffix, `None` otherwise.
    #[test]
    fn a_session_identifier_is_read_for_the_executable_it_names() {
        assert_eq!(
            the_executable_named(
                r"{0.0.0.00000000}.{1e4b6c1d}|#\Device\HarddiskVolume4\Program Files\mpv\mpv.exe%b{00000000-0000-0000-0000-000000000000}"
            )
            .as_deref(),
            Some("mpv.exe"),
            "the image at the end of the identifier, and not the path in front of it"
        );
        assert_eq!(
            the_executable_named(
                r"{0.0.0.00000000}.{1e4b6c1d}|#\Device\HarddiskVolume3\Tools\FFPLAY.EXE%b{}"
            )
            .as_deref(),
            Some("FFPLAY.EXE"),
            "an image is a program whatever case it is written in"
        );
        assert_eq!(
            the_executable_named("mpv.exe").as_deref(),
            Some("mpv.exe"),
            "an identifier that is nothing but an image names it"
        );
        assert_eq!(
            the_executable_named("{0.0.0.00000000}.{1e4b6c1d}|#%b{}"),
            None,
            "a grouped or inherited session names no image at all"
        );
        assert_eq!(the_executable_named("-"), None);
    }

    /// CONTRACT: `mixer_level` maps 0..=100 onto 0.0..=1.0 (clamped at 100) and keeps 1 -> 0.01.
    #[test]
    fn the_apps_level_is_a_mixer_slider_between_nothing_and_full() {
        assert_eq!(mixer_level(0), 0.0);
        assert_eq!(mixer_level(40), 0.4);
        assert_eq!(mixer_level(100), 1.0);
        assert_eq!(mixer_level(140), 1.0, "a slider has no above full");
        assert_eq!(
            mixer_level(1),
            0.01,
            "the slider takes fractions, so a level of 1 is audible rather than rounded to nothing"
        );
    }

    /// CONTRACT: each known `AudioSessionState` maps to its lowercase word; any other value is
    /// `unknown`, not dropped.
    #[test]
    fn every_state_the_mixer_can_report_has_a_word() {
        assert_eq!(the_state_word(State::of(AudioSessionStateActive)), "active");
        assert_eq!(
            the_state_word(State::of(AudioSessionStateInactive)),
            "inactive"
        );
        assert_eq!(
            the_state_word(State::of(AudioSessionStateExpired)),
            "expired"
        );
        assert_eq!(
            the_state_word(State::of(AudioSessionState(7))),
            "unknown",
            "a value this build has no word for is not a state it invents one for"
        );
    }

    /// CONTRACT: a session where every read failed is still a line — `unknown`, `-` for identifier /
    /// mixer / mute / endpoints, `channels refused`, an empty identity and the neighbours fixture.
    #[test]
    fn a_session_that_answered_nothing_is_written_as_nothing_rather_than_dropped() {
        let silent = Probe {
            theirs: Some(Theirs {
                state: State::Unknown,
                identity: Identity::default(),
                volume: None,
                channels: Channels::Refused,
                mute: None,
                endpoint: Endpoint::default(),
            }),
            default: None,
            ..a_session(State::Unknown, None, None)
        };

        assert_eq!(
            the_line(9504, &silent),
            "session unknown pid 9504 found 1 of 3 identifier - mixer - channels refused mute - \
             on - default - session-id - instance-id - image - neighbours 2 of 4 \
             [880 msedge.exe inactive mute no 1.000] \
             [1204 mpv.exe expired mute yes 0.000 dead]"
        );
    }

    /// CONTRACT: muted + slider up, or muted + slider unread (`None`) -> `TakeItOff`; mute off or
    /// unread -> `Nothing`. A switch this build cannot read is never thrown.
    #[test]
    fn a_muted_session_under_a_launch_that_asked_for_a_level_is_taken_off() {
        assert_eq!(
            the_warrant(Some(1.0), Some(true), 100, Engine::Mpv),
            Warrant::TakeItOff,
            "muted at a slider nobody touched is the second mute switch, and this app's own doing"
        );
        assert_eq!(
            the_warrant(Some(0.05), Some(true), 40, Engine::Mpv),
            Warrant::TakeItOff,
            "any slider that is up at all is the same finding"
        );
        assert_eq!(
            the_warrant(None, Some(true), 100, Engine::Mpv),
            Warrant::TakeItOff,
            "a slider that would not answer is not a slider at nothing: the mute is still the fault"
        );

        assert_eq!(
            the_warrant(Some(1.0), Some(false), 100, Engine::Mpv),
            Warrant::Nothing,
            "a session that is not muted has nothing to take off"
        );
        assert_eq!(
            the_warrant(None, None, 100, Engine::Mpv),
            Warrant::Nothing,
            "a mute the mixer would not report is never written to"
        );
    }

    /// CONTRACT: `launched_without_audio` (mpv at level 0) makes even a muted session `Nothing`;
    /// ffplay at 0 still warrants `TakeItOff` and is unmuted at mixer 0.0.
    #[test]
    fn a_launch_that_asked_for_no_audio_never_unmutes_a_session() {
        assert_eq!(
            the_warrant(Some(1.0), Some(true), 0, Engine::Mpv),
            Warrant::Nothing
        );
        assert_eq!(
            the_warrant(Some(1.0), Some(true), 100, Engine::Mpv),
            Warrant::TakeItOff,
            "while the same session under a launch that asked for a level is the fault itself"
        );
        assert_eq!(
            the_warrant(Some(1.0), Some(true), 0, Engine::Ffplay),
            Warrant::TakeItOff,
            "FFmpeg's player keeps its track at every level, so a mute under it is still this app's              to take off — the session is unmuted at a mixer of 0.0"
        );
    }

    /// CONTRACT: mute on with slider below `A_SLIDER_UP` (including a value that renders `0.000`) is
    /// the user's hand -> `LeaveIt` / `Cure::TurnedDown` / `turned down ... left alone` line.
    #[test]
    fn a_session_muted_with_its_slider_at_nothing_is_left_as_a_hand_left_it() {
        assert_eq!(
            the_warrant(Some(0.0), Some(true), 100, Engine::Mpv),
            Warrant::LeaveIt,
            "the slider is down, so the mute is part of the same hand"
        );
        assert_eq!(
            the_warrant(Some(0.0004), Some(true), 100, Engine::Mpv),
            Warrant::LeaveIt,
            "a slider the line would write as 0.000 is a slider at nothing"
        );

        let turned_down = Seen::there(Some(0.0), Some(true), Cure::TurnedDown);
        assert_eq!(
            the_session_word(&turned_down),
            "session mixer 0.000 mute yes left-alone"
        );
        let turned_down =
            turned_down.with_identity_and_neighbours(an_identity("mpv.exe"), some_neighbours());
        assert_eq!(
            a_cure_line(9504, &turned_down),
            Some(format!(
                "session turned down pid 9504 mixer 0.000 mute yes left alone {}",
                the_mpv_beside()
            )),
            "a film this app left alone still says so, so that nobody reads the silence as this \
             module's failure"
        );
    }

    /// CONTRACT: `Cure::Unmuted` -> `session unmuted ... was mute <beside>` + session word `cured`
    /// (verdict stays `Heard`); `Cure::Refused` -> `session unmute failed ... mute yes <beside>` +
    /// `cure-failed`; `Cure::Nothing` -> no line and session word `session mixer 1.000 mute no`.
    #[test]
    fn a_cure_and_a_cure_that_failed_are_each_written_down() {
        let muted = Seen::there(Some(1.0), Some(true), Cure::Unmuted)
            .with_identity_and_neighbours(an_identity("mpv.exe"), some_neighbours());
        assert_eq!(
            a_cure_line(23724, &muted),
            Some(format!(
                "session unmuted pid 23724 mixer 1.000 was mute {}",
                the_mpv_beside()
            )),
            "a cure carries the same identity and neighbours as the probe's line, so a cured session \
             and a clean one are compared field for field in one run"
        );
        assert_eq!(
            the_session_word(&muted),
            "session mixer 1.000 mute yes cured",
            "the read-back says both what was found and what was done about it"
        );

        let refused = Seen::there(Some(1.0), Some(true), Cure::Refused)
            .with_identity_and_neighbours(an_identity("mpv.exe"), some_neighbours());
        assert_eq!(
            a_cure_line(23724, &refused),
            Some(format!(
                "session unmute failed pid 23724 mixer 1.000 mute yes {}",
                the_mpv_beside()
            ))
        );
        assert_eq!(
            the_session_word(&refused),
            "session mixer 1.000 mute yes cure-failed"
        );

        // Clear session: read-back clause only, no cure line.
        let clear = Seen::there(Some(1.0), Some(false), Cure::Nothing);
        assert_eq!(a_cure_line(23724, &clear), None);
        assert_eq!(the_session_word(&clear), "session mixer 1.000 mute no");
    }

    /// CONTRACT: `Seen::Absent` -> `session none` and no cure line; `Seen::Refused(w)` ->
    /// `session unreadable {w}` and `session look refused pid P why {w}`.
    #[test]
    fn a_session_that_could_not_be_looked_at_is_never_written_to() {
        assert_eq!(the_session_word(&Seen::Absent), "session none");
        assert_eq!(a_cure_line(23724, &Seen::Absent), None);

        for (refused, word) in [
            (Refusal::Apartment, "apartment"),
            (Refusal::Enumerator, "enumerator"),
            (Refusal::Endpoints, "endpoints"),
        ] {
            let seen = Seen::Refused(refused);
            assert_eq!(
                the_session_word(&seen),
                format!("session unreadable {word}")
            );
            assert_eq!(
                a_cure_line(23724, &seen),
                Some(format!("session look refused pid 23724 why {word}")),
                "a look that could not be made threw no switch, and says so rather than passing over"
            );
        }
    }

    /// CONTRACT: `the_verdict_of` only touches `Verdict::Heard`: muted + `Cure::Unmuted` -> `Heard`;
    /// muted + `Nothing`/`Refused`/`TurnedDown` -> `SessionMuted`; non-`Heard` engine verdicts pass
    /// through unchanged.
    #[test]
    fn a_muted_session_reads_as_session_muted_and_never_as_heard() {
        let muted = |cure| Seen::there(Some(1.0), Some(true), cure);

        assert_eq!(
            muted(Cure::Unmuted).the_verdict_of(Verdict::Heard),
            Verdict::Heard,
            "a mute taken off is a film with its sound: the write was the whole of the fault"
        );
        for cure in [Cure::Refused, Cure::TurnedDown] {
            assert_eq!(
                muted(cure).the_verdict_of(Verdict::Heard),
                Verdict::SessionMuted,
                "{cure:?} is a film that is still silent, and no read of mpv could say so"
            );
        }

        let clear = Seen::there(Some(1.0), Some(false), Cure::Nothing);
        assert_eq!(clear.the_verdict_of(Verdict::Heard), Verdict::Heard);
        assert_eq!(
            Seen::Absent.the_verdict_of(Verdict::Heard),
            Verdict::Heard,
            "a look that found no session cannot unmake a heard film"
        );
        assert_eq!(
            Seen::Refused(Refusal::Apartment).the_verdict_of(Verdict::Heard),
            Verdict::Heard
        );
        for engine in [
            Verdict::NoTrack,
            Verdict::NoDevice,
            Verdict::Silent,
            Verdict::Unanswered,
        ] {
            assert_eq!(
                muted(Cure::Refused).the_verdict_of(engine),
                engine,
                "{engine:?} is the ladder's road and a session cannot soften it"
            );
        }
    }
}
