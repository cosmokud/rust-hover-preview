//! How a video is asked of a player: launch arguments and the pure rules behind them.
//!
//! All decisions here need no running player, so the launch argv is testable.
//!
//! GOTCHA (loop): ffplay `-loop 0` and an input-side `-ss` cannot coexist. Measured FFmpeg 9.0.2:
//! `-loop 0` alone wraps an 8 s clip 0 -> 0; `-loop 0 -ss 6` wraps 5.208 -> 5.208 (last ~2.5 s
//! A-B forever, first 6 s never shown); `-ss` after the input behaves the same. A seeked player
//! gets no loop; the rewind is the app's (`loop_is_ours`, `rewind_due`, `rewind_launch_seconds`).
//!
//! GOTCHA (hw accel): `-hwaccel` names a device, not a decoder, and ffplay brings up its Vulkan
//! renderer as soon as the flag is present. Measured FFmpeg 9.0.2: `dxva2`, `d3d11va`, `qsv` and
//! `cuda` each die of a graphics-driver access violation with no picture; the same command without
//! the flag plays in software. So the switch is mpv's alone (`video_hw.rs::video_hw_accel_wanted`).
//!
//! GOTCHA (subtitles): `-sst` is inert on this build (stream demuxed, no filter in graph, nothing
//! drawn). The working route is `-vf subtitles=<file>` (libass), with three measured edges: the
//! filter's argument is colon-separated, so a drive letter reads as an option
//! (`subtitles=D:/x.srt` fails `Unable to parse "original_size" option value`) and the path must be
//! escaped and single-quoted; an input-side `-ss` makes the filter draw nothing (cue 0.5s-3.0s:
//! `-ss 2.0` before the input leaves the frame byte-identical to no filter, after the input it
//! changes it); only text subtitles draw, and a refused or missing file fails filtergraph
//! construction and takes the player down instead of falling back to no subtitles
//! (`subtitle_filter`; `subtitle_files.rs` for what is named).
//!
//! Measured: the filter is nearly free at start — 1080p MKV + external sidecar 303 ms vs 300 ms
//! without, 2160p HEVC + embedded track 346 ms vs 342 ms; bare and `filename=` spellings give
//! byte-identical frames. Subtitles are a per-frame cost, not a per-start one.
//!
//! GOTCHA (rewind): ffplay has no key to the start of a file, so the app's loop cannot be a posted
//! key (`rewind_due`, `rewind_launch_seconds`).

use super::media_types::DerivedSubtitles;
use super::subtitles_wanted;
use super::{codecs, video_hw};
use crate::CONFIG;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;

/// The one mpv binding written to `--input-conf`: `p cycle pause`.
///
/// WHY: mpv's built-in bindings (`MBTN_LEFT_DBL` fullscreen, wheel volume) must not be live on a
/// hover overlay, and `--input-conf` alone does not remove them — hence the pair with
/// `--no-input-default-bindings`. Both flags are dropped together when the file cannot be written
/// (`mpv_args`): a player with a live mouse beats one that cannot be paused. `p` is the key the
/// pin posts to pause any player (`XREF: ffplay_window.rs::video_key_pause`, `VIDEO_PAUSE_KEY`).
pub(super) const MPV_PAUSE_BINDING: &str = "p cycle pause\n";

/// `--input-conf` path (`MPV_INPUT_CONF_NAME` under `document_cache::temp_folder()`), cached for
/// the run by `OnceLock`, or `None` if the write failed (then `mpv_args` drops both input flags).
///
/// GOTCHA: a loose file directly under `temp_folder()`, so `document_cache::discard_leftovers`
/// (startup housekeeping thread, racing `run_preview_window`) sweeps it; cache subfolders
/// (`general` for `subtitle_files.rs`, `document` for pages) are untouched. A killed run's leftover
/// is overwritten on this run's first launch, or the write fails and the answer is `None`, so stale
/// content is never read.
static MPV_INPUT_CONF: std::sync::OnceLock<Option<PathBuf>> = std::sync::OnceLock::new();

pub(super) fn mpv_input_conf() -> Option<&'static Path> {
    MPV_INPUT_CONF
        .get_or_init(|| {
            let file = crate::engines::document_cache::temp_folder().join(MPV_INPUT_CONF_NAME);
            (write_input_conf(&file)).then_some(file)
        })
        .as_deref()
}

/// Name of the binding file written under `document_cache::temp_folder()`.
const MPV_INPUT_CONF_NAME: &str = "mpv-input.conf";

/// Write `MPV_PAUSE_BINDING` to `file`; `true` iff the write landed.
///
/// CONTRACT: a failed write is not announced or fatal — it costs only the pair of input flags
/// (`mpv_args` gets `input_conf: None`; mpv's own bindings stand, see `MPV_PAUSE_BINDING`).
fn write_input_conf(file: &Path) -> bool {
    std::fs::write(file, MPV_PAUSE_BINDING).is_ok()
}

/// Whether a launch at `volume` on `engine` gets no audio track at all rather than a zero level:
/// `true` only for `Engine::Mpv` at `volume == 0` (`--aid=no`; decoder skips the whole soundtrack).
/// UNIT: `volume` percent 0..=100.
///
/// CONTRACT: FFmpeg's player is never begun without its track — its level is applied to the
/// Windows mixer session (`audio_session.rs::ask_the_mixer`), so level 0 is a session at 0.
pub(super) fn launched_without_audio(engine: Engine, volume: u32) -> bool {
    engine == Engine::Mpv && volume == 0
}

/// `launched_without_audio(Engine::Mpv, volume)`: mpv's no-track rule (`--aid=no` at level 0).
///
/// XREF callers: `video_playback.rs::start_mpv_video_playback` (stored as `audio_off` via
/// `mpv_ipc.rs::remember_pipe`), `mpv_resident.rs` (begun/serve),
/// `playback_trace.rs::EngineAnswers::verdict`.
pub(super) fn mpv_launched_without_audio(volume: u32) -> bool {
    launched_without_audio(Engine::Mpv, volume)
}

/// Which player a launch begins: named first on a launch/trace line and the key `AudioForm` uses
/// to spell a film's sound per engine.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Engine {
    /// mpv: controllable while it runs over its named IPC pipe (`mpv_ipc.rs`).
    Mpv,
    /// FFmpeg's `ffplay`: no IPC; only posted window keys (`ffplay_window.rs::video_key_pause`).
    Ffplay,
}

impl Engine {
    /// Engine name as written in trace lines (`"mpv"` / `"ffplay"`).
    pub(super) fn word(self) -> &'static str {
        match self {
            Self::Mpv => "mpv",
            Self::Ffplay => "ffplay",
        }
    }
}

/// The sound a launch gives its film: one decision, spelled per engine.
///
/// Level 0 on mpv is `NoTrack` (`--aid=no`; decoder skips the soundtrack; a later level > 0 asks
/// `aid` back to `auto` via `mpv_ipc.rs::set_volume` -> `ask_for_a_track`). FFmpeg's player keeps
/// its track at every level; its level is the mixer's (`audio_session.rs::ask_the_mixer`).
///
/// INVARIANT: both launch routes and the trace line are built from this one value, so they cannot
/// disagree on what level 0 means; what the player actually did is read separately from
/// `playback_trace.rs::EngineAnswers::verdict`.
#[derive(Clone, Copy, PartialEq, Debug)]
pub(super) enum AudioForm {
    /// No audio track selected: `--aid=no` on mpv; `word(Ffplay)` spells `-an`.
    /// GOTCHA: `AudioForm::of` yields this only for `Engine::Mpv` at level 0, so the ffplay arms
    /// (`word`, the `-an` branch in `video_playback.rs`) are defensive and unreachable via `of`.
    NoTrack,
    /// Playing at `level` (UNIT: percent 0..=100) with measured loudness `gain` (linear volume
    /// factor; `None` = unmeasured, no filter).
    Level { level: u32, gain: Option<f64> },
}

impl AudioForm {
    /// The rule: `NoTrack` iff `launched_without_audio(engine, volume)`, else `Level` with
    /// `volume`/`gain` unchanged.
    pub(super) fn of(engine: Engine, volume: u32, gain: Option<f64>) -> Self {
        if launched_without_audio(engine, volume) {
            Self::NoTrack
        } else {
            Self::Level {
                level: volume,
                gain,
            }
        }
    }

    /// Trace/guard word for this form on `engine`: `aid=no` / `-an`, or `volume=<level>` /
    /// `mixer=<level>` plus `gain=<f64:.4>` or `gain=none`.
    pub(super) fn word(self, engine: Engine) -> String {
        match self {
            Self::NoTrack => match engine {
                Engine::Mpv => "aid=no".to_string(),
                Engine::Ffplay => "-an".to_string(),
            },
            // mpv takes the level as its own percent; ffplay takes none in argv and is turned
            // down at the mixer, so its word names `mixer=` (`audio_session.rs::ask_the_mixer`).
            Self::Level { level, gain } => {
                let level = match engine {
                    Engine::Mpv => format!("volume={level}"),
                    Engine::Ffplay => format!("mixer={level}"),
                };
                match gain {
                    Some(gain) => format!("{level} gain={gain:.4}"),
                    None => format!("{level} gain=none"),
                }
            }
        }
    }

    /// The `-af` filter for FFmpeg's player, or `None`: only the measured `gain`
    /// (`volume=<gain:.4>`), never the app's level (the mixer's job,
    /// `audio_session.rs::ask_the_mixer`). `NoTrack` or unmeasured `gain` -> `None`.
    pub(super) fn ffplay_filter(self) -> Option<String> {
        match self {
            Self::NoTrack => None,
            Self::Level { gain, .. } => gain.map(|gain| format!("volume={gain:.4}")),
        }
    }
}

/// Argument vector for an mpv launch; callers append focus/resident extras afterwards.
///
/// No `--focus-on*` flag here: an option an older mpv cannot parse fails the launch. Launches that
/// must not activate append `hover_focus_switch(the_focus_on_support())` after this list
/// (`video_playback.rs::start_mpv_video_playback` when `must_not_activate`; `mpv_resident.rs`).
///
/// Switches are arguments, not read here: the caller reads config/env once at launch and tests pin
/// the argv (`video_hw.rs::video_hw_accel_wanted`, `video_probe.rs::subtitles_wanted`).
///
/// Sound: mpv level 0 is `NoTrack` (`--aid=no`; `AudioForm`); ffplay keeps its track and is turned
/// down at the mixer. Unmeasured gain (`None`) emits no `--af`; the measurement runs on its own
/// thread (`audio_engine.rs::spawn_gain_scan`). The no-audio choice is recorded beside the pipe
/// (`mpv_launched_without_audio`, `mpv_ipc.rs::remember_pipe`).
///
/// Trace: `traced` adds exactly `--terminal=yes` + `--msg-level=all=warn,ao=v,audio=v`; an untraced
/// launch is byte-for-byte the pre-trace argv (`playback_trace.rs::asked`).
#[allow(clippy::too_many_arguments)] // Each one is a fact about the launch, and a struct of them would be a type for one call.
pub(super) fn mpv_args(
    path: &Path,
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    start: f64,
    hold: bool,
    volume: u32,
    gain: Option<f64>,
    hw_accel: bool,
    subtitles: bool,
    input_conf: Option<&Path>,
    ipc: &str,
    flip: bool,
    ontop: bool,
    traced: bool,
) -> Vec<String> {
    let mut args: Vec<String> = vec![
        // Positional film path first, then `--no-config`: a user `mpv.conf` cannot enable OSC or
        // mouse bindings; the flags below are the whole launch policy.
        path.to_string_lossy().into_owned(),
        "--no-config".to_string(),
    ];

    // Traced launches only: `--terminal=yes` makes mpv log without a console, and on Windows the
    // log goes to stdout (measured mpv 0.41: missing file -> 134 bytes stdout, 0 bytes stderr, with
    // or without the flag) — the drained pipe is stdout (`player_logs.rs::drain_a_player_log`).
    // `all=warn` caps module verbosity (`info` is a line per track/filter/device).
    //
    // GOTCHA: `ao` and `audio` are raised to `v` because a refused/retried/`null`/invalidated audio
    // output is reported only there — `all=warn` leaves a silent launch with no reason in the log
    // (three captured traces). `v` puts the driver HRESULT next to the read-back that gave up
    // (`playback_trace.rs`, `audio_guard.rs`).
    //
    // Untraced launch gets neither flag: argv stays byte-identical to the pre-trace line.
    if traced {
        args.push("--terminal=yes".to_string());
        args.push("--msg-level=all=warn,ao=v,audio=v".to_string());
    }

    // ORDER: `--no-input-default-bindings` and `--input-conf` are emitted together or not at all
    // (`MPV_PAUSE_BINDING`: built-ins must go, `p` must stay).
    if let Some(input_conf) = input_conf {
        args.push("--no-input-default-bindings".to_string());
        args.push(format!("--input-conf={}", input_conf.to_string_lossy()));
    }

    args.push("--no-osc".to_string());
    args.push("--no-border".to_string());
    // `--window-dragging=no`: mpv's default left-button window drag must never fight the pin's
    // drag handle (`pin_input.rs::press_the_pin`), or the tick snaps the film back ("magnet"
    // borders). The pin band's hit-test fact is separate; this refusal is unconditional.
    args.push("--window-dragging=no".to_string());
    // `--ontop` when the launch wants a topmost band: mpv holds its window above others from its
    // first frame, before this app has found the handle; the app's half is the periodic raise
    // (`video_playback.rs::player_order`, `place_player_window`). Without the flag the film is
    // covered by Explorer on click while the pin band keeps taking presses.
    //
    // Host/thumbnail road passes `ontop=false`: the player window is shown behind/through a DWM
    // thumbnail (`pin_film_thumbnail.rs`).
    if ontop {
        args.push("--ontop".to_string());
    }
    // `--geometry=<w>x<h>+x+y`, explicit `+` signs even for negatives: mpv reads `+-2160` as a
    // coordinate, a bare `-2160` as an offset from the far edge. Measured mpv 0.41.0, primary
    // 3440x1440 + second display at (3440,-2160): `+3540+-2060` lands on the second display; size
    // alone centres on the primary at (1520,570).
    args.push(format!("--geometry={width}x{height}+{x}+{y}"));
    // `--vo=gpu-next` (libplacebo renderer) is being measured, not permanently chosen: tried for
    // black band / redraw and judder symptoms; `--gpu-api=d3d11` and `--d3d11-flip=*` apply to it
    // as to `vo=gpu`. Revert by deleting; A/B looks at resize, colour, scale, HDR files and
    // `--hwdec=auto`.
    args.push("--vo=gpu-next".to_string());
    args.push("--gpu-api=d3d11".to_string());
    // `--d3d11-flip`: default `no` (bitblt). `flip=true` asks for the flip model only on the
    // thumbnail road via the `RHP_THUMBNAIL_FLIP=1` knob (`the_thumbnail_swapchain_flip`,
    // `video_playback.rs::start_mpv_video_playback`): the compositor scales a flip buffer to the
    // client area by construction instead of relying on mpv catching `WM_SIZE`; a bitblt buffer a
    // size behind presents 1:1 (cropped or small in black, `pin_film_thumbnail.rs`). No conflict
    // with `--gpu-api=d3d11`, `--vo=gpu-next` or `--hwdec=auto` d3d11va interop.
    //
    // GOTCHA: an invisible (layered) source cannot have a flip-model swapchain, so the caller
    // passes `flip=false` and traces the knob as read-and-overruled.
    // GOTCHA: the resident always passes `flip=false` (`mpv_resident.rs`).
    args.push(
        if flip {
            "--d3d11-flip=yes"
        } else {
            "--d3d11-flip=no"
        }
        .to_string(),
    );

    // `--hwdec=auto` / `no`: mpv's own safe list + software fallback; no device is measured or
    // named here (`video_hw.rs::video_hw_accel_wanted` is mpv's switch alone).
    args.push(if hw_accel {
        "--hwdec=auto".to_string()
    } else {
        "--hwdec=no".to_string()
    });

    // Subtitles on: `--sub-auto=fuzzy` (mpv's sidecar discovery, explicit) and mpv picks tracks.
    // Off: `--sid=no` (select none of the film's own) + `--sub-auto=no` (load no sidecars) — the
    // tray row must not lie for mpv users.
    if subtitles {
        args.push("--sub-auto=fuzzy".to_string());
    } else {
        args.push("--sid=no".to_string());
        args.push("--sub-auto=no".to_string());
    }

    // `--keep-open=yes`: stop on the last frame instead of exiting — the app's loop clock watches
    // it and begins the next pass (`video_hw.rs::video_loop_tick`); an exited player would end
    // the pass unobserved.
    args.push("--keep-open=yes".to_string());

    // `--keep-open-pause=no`: stop at EOF without setting `pause`. With mpv's default (`pause`
    // set), replaying a finished film is a seek + unpause against a paused player and the picture
    // blinks out; a stopped player resumes from the seek alone, matching the loop wrap
    // (`pin_playback.rs::toggle_pinned_playback`, `video_hw.rs::video_loop_tick`). Pass end is
    // read off the app clock either way (`video_retire.rs::pass_ended`).
    args.push("--keep-open-pause=no".to_string());

    // Bounded preview budget: demuxer forward cache 64 MiB, back cache 16 MiB (seek return), lavc
    // software decode 4 threads (defaults grow with read-ahead and core count).
    args.push("--demuxer-max-bytes=64MiB".to_string());
    args.push("--demuxer-max-back-bytes=16MiB".to_string());
    args.push("--vd-lavc-threads=4".to_string());

    // `--start` only when > 0 (no `--start=0`); UNIT: seconds, 3 decimals.
    if start > 0.0 {
        args.push(format!("--start={start:.3}"));
    }

    // Hold handover (`hold`): start paused (`--pause`) on an exact seek (`--hr-seek=yes`) to the
    // second a hover froze on, so the pin's player stands on that frame until
    // `pin_film_host.rs::settle_pin_handover` releases it; a playing start would advance past it.
    if hold {
        args.push("--hr-seek=yes".to_string());
        args.push("--pause".to_string());
    }

    // Sound per `AudioForm` (the same rule the ffplay route's args are built from).
    match AudioForm::of(Engine::Mpv, volume, gain) {
        AudioForm::NoTrack => args.push("--aid=no".to_string()),
        AudioForm::Level { level, gain } => {
            args.push(format!("--volume={level}"));

            // Measured gain via mpv's documented `lavfi=[volume=<gain>]` bridge: bare
            // `--af=volume=` reaches the filter only through mpv's automatic bridge, which the
            // manual says neither verifies arguments nor supports help output. `NoTrack` adds no
            // filter.
            if let Some(gain) = gain {
                args.push(format!("--af=lavfi=[volume={gain:.4}]"));
            }
        }
    }

    // Named IPC pipe (mpv-only): volume, seek, pause and subtitle step go down it instead of
    // restarting the player (`mpv_ipc.rs`); the name is unique per launch (`next_pipe_name`).
    args.push(format!(r#"--input-ipc-server=\\.\pipe\{ipc}"#));

    args
}

/// Prototype knob (not a setting): `RHP_THUMBNAIL_FLIP=1` asks the thumbnail-road mpv launch for
/// a flip-model swapchain instead of bitblt, so the compositor scales the buffer to the client
/// area (picture fills the window without catching `WM_SIZE`; see `mpv_args`).
///
/// CONTRACT: only the exact value `1` is on; anything else/unset is the default road (an A/B of
/// two runs). The resident always passes `flip=false`.
const THUMBNAIL_FLIP_VARIABLE: &str = "RHP_THUMBNAIL_FLIP";

/// Reads `RHP_THUMBNAIL_FLIP` (`THUMBNAIL_FLIP_VARIABLE`) at launch time; a running player keeps
/// the model it was begun with.
pub(super) fn the_thumbnail_flip_knob() -> bool {
    thumbnail_flip_from(std::env::var_os(THUMBNAIL_FLIP_VARIABLE).as_deref())
}

/// Knob parser: `true` only for exactly `1`; `None` and every other value are `false`.
fn thumbnail_flip_from(value: Option<&std::ffi::OsStr>) -> bool {
    value.is_some_and(|value| value == std::ffi::OsStr::new("1"))
}

/// Effective flip-model choice on the thumbnail road: the knob, unless the source is invisible.
///
/// GOTCHA: a layered window (`WS_EX_LAYERED`, invisible road `RHP_THUMBNAIL_INVISIBLE`, see
/// `pin_film_thumbnail.rs::the_source_is_invisible`) cannot have a flip-model swapchain, so it
/// always gets bitblt whatever the knob says; `video_playback.rs::start_mpv_video_playback` traces
/// the knob as read-and-overruled when ignored.
pub(super) fn the_thumbnail_swapchain_flip(asked: bool, invisible: bool) -> bool {
    asked && !invisible
}

/// Which "do not take the foreground" spelling the installed mpv parses — measured per build, not
/// a documented option set: `--focus-on=never` (current) or `--focus-on-open=no` (removed older
/// spelling; some builds may still accept it, this machine's mpv 0.41.0 rejects it). See
/// `the_builds_focus_on_answer`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum FocusOnSupport {
    /// `--focus-on=never` parsed.
    Never,
    /// `--focus-on=never` refused, `--focus-on-open=no` parsed.
    OpenOnly,
    /// Both refused: `hover_focus_switch` returns `None`.
    Neither,
}

/// The `--focus-on*` switch appended to an mpv launch that must not activate, or `None` when the
/// build parses neither spelling (`FocusOnSupport`).
///
/// CONTRACT: pure lookup so tests can pin it; `mpv_args` never emits it.
/// `video_playback.rs::start_mpv_video_playback` appends it when `must_not_activate` (all three
/// callers pass `true`: hover, pin, hover fallback) and `mpv_resident.rs` appends it too — not
/// hover-only despite the name. GOTCHA: an unknown `--focus-on*` flag fails mpv's start, so
/// `Neither` must append nothing.
pub(super) fn hover_focus_switch(support: FocusOnSupport) -> Option<&'static str> {
    match support {
        FocusOnSupport::Never => Some("--focus-on=never"),
        FocusOnSupport::OpenOnly => Some("--focus-on-open=no"),
        FocusOnSupport::Neither => None,
    }
}

/// Probe result; `None` until `probe_focus_on_once` writes it (stays `None` if no mpv resolved).
static FOCUS_ON_SUPPORT: Mutex<Option<FocusOnSupport>> = Mutex::new(None);

/// Set before the probe thread spawns (`swap`), so only one probe ever runs; a failed or no-mpv
/// probe still leaves it true (no retry this run).
static FOCUS_ON_ASKED: AtomicBool = AtomicBool::new(false);

/// Ask the installed mpv once, on a spawned thread, which `--focus-on*` switch it parses and store
/// it in `FOCUS_ON_SUPPORT`.
///
/// WHY thread: the answer is run-wide and a hover must not wait on it; called at preview-window
/// start (`event_loop.rs::run_preview_window`). A launch before the answer exists sees `Neither`
/// and appends nothing.
///
/// shortcut: the answer is kept for the run even if the mpv path or binary changes; re-probe when
/// the mpv path setting changes.
pub(super) fn probe_focus_on_once() {
    if FOCUS_ON_ASKED.swap(true, Ordering::AcqRel) {
        return;
    }

    std::thread::spawn(|| {
        let chosen = CONFIG
            .lock()
            .map(|config| config.mpv_path.clone())
            .unwrap_or_default();
        let Some(program) = video_hw::mpv_program(&chosen, &codecs::mpv_installs()) else {
            return;
        };
        let support = the_builds_focus_on_answer(&program);
        if let Ok(mut held) = FOCUS_ON_SUPPORT.lock() {
            *held = Some(support);
        }
    });
}

/// Cached probe answer; `Neither` when unanswered (`None`), lock poisoned, or no mpv resolved.
pub(super) fn the_focus_on_support() -> FocusOnSupport {
    FOCUS_ON_SUPPORT
        .lock()
        .ok()
        .and_then(|held| *held)
        .unwrap_or(FocusOnSupport::Neither)
}

/// Test-only: seed the cache and set `FOCUS_ON_ASKED` so no real probe can overwrite it.
#[cfg(test)]
pub(super) fn pretend_the_build_answers(support: FocusOnSupport) {
    FOCUS_ON_ASKED.store(true, Ordering::Release);
    if let Ok(mut held) = FOCUS_ON_SUPPORT.lock() {
        *held = Some(support);
    }
}

/// Probe the build: `--focus-on=never`, else `--focus-on-open=no`, else `Neither`.
///
/// GOTCHA: `--version` is useless as a probe — measured mpv 0.41.0: it short-circuits before option
/// parsing, so `--version --focus-on=never` and `--version --focus-on-open=no` both exit 0.
/// `--input-test` parses options and exits: measured exit 0 for `--focus-on=never`, exit 1 for
/// `--focus-on-open=no` or any unknown option. Costs ~0.1 s, decodes nothing.
fn the_builds_focus_on_answer(program: &Path) -> FocusOnSupport {
    if mpv_accepts_the_switch(program, "--focus-on=never") {
        FocusOnSupport::Never
    } else if mpv_accepts_the_switch(program, "--focus-on-open=no") {
        FocusOnSupport::OpenOnly
    } else {
        FocusOnSupport::Neither
    }
}

/// `true` iff `mpv --no-config --no-terminal --input-test <switch>` exits success; spawn failure
/// is `false`.
fn mpv_accepts_the_switch(program: &Path, switch: &str) -> bool {
    super::engine_processes::hidden_command(program)
        .args(["--no-config", "--no-terminal", "--input-test", switch])
        .stdin(std::process::Stdio::null())
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .status()
        .map(|status| status.success())
        .unwrap_or(false)
}

/// mpv `--geometry` size, in primary-display units, for a box of `width` x `height` on a display
/// at `display_dpi` (primary at `primary_dpi`).
///
/// WHY: mpv creates its window on the primary (`CW_USEDEFAULT`) and applies the geometry there;
/// crossing to a display of another scale, Windows sends `WM_DPICHANGED` with a rect preserving
/// logical size and mpv takes it verbatim (`w32->windowrc = *rc;` under `case WM_DPICHANGED` in
/// `video/out/w32_common.c`) — so the window comes out at asked size x display_dpi/primary_dpi.
/// Measured mpv 0.41.0, primary 3440x1440 @96 DPI, second 3840x2160 @192 DPI at (3440,-2160),
/// `GetWindowRect` every 1 ms: `--geometry=2864x1611+4416+-2160` visible at 5728x3222 (twice the
/// box, wider than the display); `--geometry=480x270+4160+-1755` visible at 960x540. Asked at
/// primary scale: 1432x805 opens 2864x1610, 240x135 opens 480x270, same box on primary opens
/// unchanged. `--hidpi-window-scale=yes`, `--force-window-position=yes`, `--auto-window-resize=no`
/// each leave it doubled; `--screen=1` moves offsets only.
///
/// CONTRACT: equal DPIs -> unchanged; else each axis is
/// `(v * primary_dpi / display_dpi).round().max(1)`.
/// GOTCHA: non-exact ratios land a pixel out until the tick asserts the box
/// (`video_playback.rs::ensure_video_window_topmost`). shortcut: DPI ratio only, nothing finer;
/// assumes mpv creates its window on the primary. Revisit if mpv re-applies geometry after a DPI
/// change.
pub(super) fn mpv_box_size(
    width: i32,
    height: i32,
    display_dpi: u32,
    primary_dpi: u32,
) -> (i32, i32) {
    if display_dpi == primary_dpi {
        return (width, height);
    }

    let on_the_primarys_scale = f64::from(primary_dpi) / f64::from(display_dpi);

    (
        (f64::from(width) * on_the_primarys_scale).round().max(1.0) as i32,
        (f64::from(height) * on_the_primarys_scale).round().max(1.0) as i32,
    )
}

/// Sidecar subtitle extensions, preferred in this order by the plain-stem swap (`srt`, `ass`,
/// `ssa`); the language-tagged fallback accepts any of the three (ties settled by path sort).
const SIDECAR_EXTENSIONS: [&str; 3] = ["srt", "ass", "ssa"];

/// Subtitle filter value (`subtitles='<escaped>'[:fontsdir='<escaped>']`) for a video, or `None`
/// (play without subtitles).
///
/// CONTRACT precedence: present + spellable sidecar > present + spellable copied track > `None`.
/// Never names the film's own stream: a `subtitles` filter on the film streams the whole container
/// before its first subtitle — measured cold 1.4 GB MKV 14 904 ms / 1 423 MB vs 492 ms / 41 MB
/// from the 30 KB `.ass` copy — beyond `video_playback.rs::VIDEO_START_WAIT_SECS` (10 s), so the
/// preview is killed and, with the failure cached in the geometry entry, stays broken until that
/// entry is dropped. Pending copy, failed copy, and no small form all return `None`.
///
/// Only libass-drawable text files are named (`AV_CODEC_PROP_TEXT_SUB`; a refused file fails
/// filtergraph construction and the player exits with no window): sidecar via `SIDECAR_EXTENSIONS`
/// (`sidecar_for`), copy via `subtitle_files.rs::resolve` (`drawable_copy`).
///
/// GOTCHA: every named path is `is_file()`-checked at call time (a sidecar renamed away leaves a
/// stale cached answer; a filter on a missing file fails the launch); a stat only, no directory
/// read. A `fontsdir` is added only when the dumped fonts folder `is_dir()` and is spellable.
///
/// `track` is the subtitle-relative 0-based index (`media_types.rs::SubtitleStreams`) selecting a
/// copied file (copies are whole files, no `si=`). Out-of-range or `None` clamps to index 0;
/// GOTCHA: index 0, not the first copied slot — slot 0 `None` yields `None`.
pub fn subtitle_filter(
    sidecar: Option<&Path>,
    derived: Option<&DerivedSubtitles>,
    track: Option<usize>,
) -> Option<String> {
    // Sidecar: whole file, no `si=`; named only while present (`is_file`) and spellable.
    if let Some(sidecar) = sidecar
        .filter(|sidecar| sidecar.is_file())
        .and_then(spelled)
    {
        return Some(format!("subtitles='{sidecar}'"));
    }

    // Copied track: whole file, no `si=`; `fontsdir=` added when the extraction's fonts folder is
    // present and spellable (embedded styles name faces the film carries, not the machine's).
    let derived = derived?;
    let track = track
        .filter(|track| *track < derived.tracks.len())
        .unwrap_or(0);
    let track_file = derived
        .track(track)
        .filter(|track_file| track_file.is_file())
        .and_then(spelled)?;

    let fonts = derived
        .fonts
        .as_deref()
        .filter(|fonts| fonts.is_dir())
        .and_then(spelled);

    Some(match fonts {
        Some(fonts) => format!("subtitles='{track_file}':fontsdir='{fonts}'"),
        None => format!("subtitles='{track_file}'"),
    })
}

/// Sidecar subtitle file beside `path`, if any: the plain `<stem>.<ext>` swap first, else one
/// `read_dir` of the film's folder for a language-tagged `<stem>.<tag>.<ext>`.
///
/// The extension is swapped (`path.with_extension("")`, then each of `SIDECAR_EXTENSIONS`), never
/// appended: `a.b.mkv` -> `a.b.srt`; `episode.mkv.srt` is read by no player and is refused because
/// its tag equals the video's own extension (`mkv`).
///
/// Language-tagged fallback: any non-empty `<tag>`, no code table (codes are unbounded); case-blind
/// like Windows path lookup. Reached only when the plain swap misses; one folder read (measured
/// 1.9 ms over 1200 files vs ~300 ms launch), no recursion — another film's sidecar is not this
/// film's.
///
/// CONTRACT: gated by `subtitles_wanted()` (`video_probe.rs::subtitles_wanted`), `None` when off.
/// Production caller is `video_probe.rs::probe_video_geometry`, which caches the answer with the
/// geometry; unit tests call it directly.
pub(super) fn sidecar_for(path: &Path) -> Option<std::path::PathBuf> {
    // Gate: `video_probe.rs::probe_video_geometry` asks only when subtitles are wanted; re-checked
    // here so no caller can start the folder `read_dir` while the switch is off.
    if !subtitles_wanted() {
        return None;
    }

    let stem = path.with_extension("");

    if let Some(sidecar) = SIDECAR_EXTENSIONS
        .iter()
        .map(|extension| stem.with_extension(extension))
        .find(|candidate| candidate.is_file())
    {
        return Some(sidecar);
    }

    // Case-blind (lowercased prefix/stem/extension): Windows opens either case, and a title-cased
    // folder must match the same rule.
    let own_extension = path
        .extension()
        .map(|extension| extension.to_string_lossy().to_lowercase());
    let prefix = format!("{}.", stem.file_name()?.to_string_lossy().to_lowercase());
    let folder = path
        .parent()
        .filter(|folder| !folder.as_os_str().is_empty())
        .unwrap_or(Path::new("."));

    let mut named: Vec<std::path::PathBuf> = std::fs::read_dir(folder)
        .ok()?
        .filter_map(|entry| {
            let entry = entry.ok()?;
            if !entry.file_type().is_ok_and(|kind| kind.is_file()) {
                return None;
            }

            let candidate = entry.path();
            let extension = candidate.extension()?.to_string_lossy().to_lowercase();
            if !SIDECAR_EXTENSIONS.contains(&extension.as_str()) {
                return None;
            }

            let stem = candidate.file_stem()?.to_string_lossy().to_lowercase();
            let tag = stem.strip_prefix(&prefix)?;

            (!tag.is_empty() && Some(tag) != own_extension.as_deref()).then_some(candidate)
        })
        .collect();

    // Deterministic pick: `read_dir` order is unspecified and `episode.de.srt` + `episode.en.srt` are
    // equally valid (no language preference is read from tracks), so sort for a stable answer.
    named.sort();
    named.into_iter().next()
}

/// Path characters the `subtitles` filtergraph reads as punctuation and that must be backslash-escaped.
///
/// UNIT: measured set, not derived from a grammar — FFmpeg 9.0.2 `vf_subtitles` logs the filename it
/// was handed verbatim when it cannot open it, and each char was read back as itself once escaped.
/// GOTCHA: `%` is escaped although it also survives unescaped inside single quotes (expansion is not
/// applied there); kept because `%` is the filtergraph's own expansion character.
/// GOTCHA: apostrophe is deliberately absent — it is the eighth punctuation char and the only one
/// that cannot be escaped through both parsers; `spelled` refuses such a path (see
/// `escape_filter_path`). Space, `&`, `#`, `+`, `(`, `)` need no escape and are pinned by the test.
const FILTERGRAPH_PUNCTUATION: [char; 7] = [':', ',', ';', '[', ']', '=', '%'];

/// Escape `path` for the `subtitles` filter argument; unquoted — `subtitle_filter` adds `'...'`.
///
/// UNIT: filtergraph syntax, not shell. Two stacked parsers: the filtergraph strips the quotes, then
/// the filter's option parser reads what is left. `\` -> `/` (a literal `\` would be spent as an
/// escape by the option parser) and `FILTERGRAPH_PUNCTUATION` chars get a `\` prefix.
/// GOTCHA: quoting is load-bearing — inside `'...'` a `\` is literal, so `subtitles='D\:/x.srt'`
/// draws while unquoted `subtitles=D\:/x.srt` lets the filtergraph consume the `\` and fails
/// (`Unable to parse "original_size" option value`, measured FFmpeg 9.0.2).
/// GOTCHA: apostrophe is not handled here — inside quotes `\'` ends the quoted run and the option
/// parser starts another; measured `it's.mkv` reaches the filter as `its.mkv` (wrong file, no error).
/// `spelled` refuses such paths.
pub fn escape_filter_path(path: &Path) -> String {
    let mut escaped = String::with_capacity(path.to_string_lossy().len());

    for character in path.to_string_lossy().chars() {
        match character {
            '\\' => escaped.push('/'),
            punctuation if FILTERGRAPH_PUNCTUATION.contains(&punctuation) => {
                escaped.push('\\');
                escaped.push(punctuation);
            }
            plain => escaped.push(plain),
        }
    }

    escaped
}

/// `escape_filter_path(path)`, or `None` when `path` contains an apostrophe.
/// CONTRACT: the sole refusal, never a substitution — a filter naming a missing file fails to load,
/// and one naming a different missing file fails the same way while looking like success (see
/// `escape_filter_path`).
fn spelled(path: &Path) -> Option<String> {
    (!path.to_string_lossy().contains('\'')).then(|| escape_filter_path(path))
}

/// Whether the loop must be this app's own: true iff the launch passed a start second (`seeked`).
///
/// CONTRACT: `false` keeps ffplay's `-loop 0` (a self-wrapping player never reaches EOF/exit under a
/// hover, which starts at 0); `true` omits it.
/// GOTCHA: ffplay `-loop 0` + input `-ss` wraps at the seek, not at 0 — measured FFmpeg 9.0.2: an 8 s
/// clip with `-ss 6` wraps 5.208 -> 5.208, so the first ~6 s are never shown; the same with `-ss`
/// after the input. No ffplay option gives "start at N, loop whole file", so the rewind is a relaunch
/// (`rewind_due`).
pub fn loop_is_ours(seeked: bool) -> bool {
    seeked
}

/// Start second of a loop this app relaunches: always `0.0`.
///
/// WHY a relaunch rather than a key: ffplay has no absolute seek key (`fftools/ffplay.c` tag
/// `n9.0.2`, `event_loop`) — every seek key is a fixed increment (Left/Right 10 s, Up/Down 60 s,
/// `PageUp`/`PageDown` 600 s or a chapter), no Home/Ctrl-home. `Down` clamps to 0 on a clip under 60 s
/// and looks like go-to-start, but on a 10-min film it steps 10 -> 9 -> 8 min while the zeroed app
/// clock still reads 0. A relaunch at 0 with no `-ss` (the launch a hover already gets; cannot be
/// combined with ffplay `-loop 0`, see `loop_is_ours`) costs one window teardown/raise per pass, in
/// exchange for each pass being the whole film.
/// XREF: `src/ui/preview_window/video_hw.rs::video_loop_action`,
/// `src/ui/preview_window/pin_playback.rs::restart_pinned_player`.
pub fn rewind_launch_seconds() -> f64 {
    0.0
}

/// How long before the measured end the rewind fires, in seconds.
///
/// UNIT: seconds; `0.1` — wide enough to span several app ticks (`DEFAULT_TICK_MS` = 15 ms) and
/// narrow enough not to visibly cut a watched loop short.
/// WHY early: at end-of-file the player window has already closed, so a rewind "at the end" would
/// relaunch an exited player (the rewind is a relaunch, see `rewind_launch_seconds`).
pub const REWIND_MARGIN_SECS: f64 = 0.1;

/// Whether the loop rewind is due now.
///
/// CONTRACT: `false` unless all hold: `playing`; `duration` is `Some(d)` with `d > REWIND_MARGIN_SECS`;
/// `position >= d - REWIND_MARGIN_SECS`.
/// WHY each refusal: a held film must not jump to 0; an unmeasured duration has no end to be near
/// (and a launch at 0 has nothing to be saved from); `d <= REWIND_MARGIN_SECS` puts every second
/// inside the margin (would rewind the instant it began). UNIT: seconds.
pub fn rewind_due(playing: bool, duration: Option<f64>, position: f64) -> bool {
    if !playing {
        return false;
    }

    let Some(duration) = duration.filter(|d| *d > REWIND_MARGIN_SECS) else {
        return false;
    };

    position >= duration - REWIND_MARGIN_SECS
}

#[cfg(test)]
mod tests {
    use super::super::subtitle_files::VideoSubtitlesSetting;
    use super::*;
    use std::path::PathBuf;

    /// Test pipe name, and the `--input-ipc-server` flag it becomes (mpv-only; ffplay has no IPC).
    const IPC: &str = "test-pipe";
    const IPC_ARG: &str = r"--input-ipc-server=\\.\pipe\test-pipe";

    /// Windows drive colon and separators are escaped: `\` -> `/`, `:` -> `\:`.
    #[test]
    fn a_windows_path_is_escaped_for_the_filter_that_reads_it() {
        assert_eq!(
            escape_filter_path(&PathBuf::from(r"D:\video\clip.srt")),
            "D\\:/video/clip.srt",
            "the drive colon must be escaped and the separators need no escape of their own"
        );
    }

    /// Every `FILTERGRAPH_PUNCTUATION` char is escaped; six chars a Windows path may hold are left
    /// plain.
    ///
    /// Regression: once only the drive colon was escaped. Unescaped `,`/`;` end the chain, `[`/`]`
    /// are filter labels, `=` separates a filter's options, `%` is the expansion char — any one takes
    /// the whole chain down. Measured FFmpeg 9.0.2 via `vf_subtitles`' open-failure log: every char
    /// came back as itself. The second half pins ` `, `&`, `#`, `+`, `(`, `)` untouched (escaping
    /// would name a file that is not there).
    #[test]
    fn every_character_the_filtergraph_reads_as_punctuation_survives_the_escaping() {
        for (character, escaped) in [
            (':', "\\:"),
            (',', "\\,"),
            (';', "\\;"),
            ('[', "\\["),
            (']', "\\]"),
            ('=', "\\="),
            ('%', "\\%"),
        ] {
            let path = PathBuf::from(format!("D:\\films\\a{character}b.srt"));

            assert_eq!(
                escape_filter_path(&path),
                format!("D\\:/films/a{escaped}b.srt"),
                "the filtergraph reads `{character}` as its own punctuation, so it has to reach the \
                 filter escaped; unescaped it ends the chain and takes the picture down with it"
            );
        }

        for character in [' ', '&', '#', '+', '(', ')'] {
            let path = PathBuf::from(format!("D:\\films\\a{character}b.srt"));

            assert_eq!(
                escape_filter_path(&path),
                format!("D\\:/films/a{character}b.srt"),
                "`{character}` is in a Windows path and means nothing to a filtergraph, so escaping \
                 it would put a backslash in the filename and name a file that is not there"
            );
        }
    }

    /// Apostrophe in a path is refused (`None`), not spelled: `it's.mkv` reaches the filter as
    /// `its.mkv` (FFmpeg 9.0.2) — opens a different file silently.
    ///
    /// GOTCHA: apostrophe is the eighth punctuation char and absent from
    /// `FILTERGRAPH_PUNCTUATION`; it is punctuation to both stacked parsers, so escaping it inside
    /// quotes leaves a bare `'`. Refusing beats drawing the wrong file.
    #[test]
    fn a_path_that_cannot_be_spelled_is_refused_rather_than_silently_changed() {
        let dir = std::env::temp_dir().join(format!("hl-apostrophe-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let sidecar = dir.join("episode's cut.srt");
        std::fs::write(&sidecar, b"1\n").expect("a stand-in sidecar is writable");

        assert_eq!(
            subtitle_filter(Some(&sidecar), None, None),
            None,
            "an apostrophe cannot be escaped through both parsers: escaped, it survives as a bare \
             `'` and the filter opens `episodes cut.srt` instead, quietly. A film with subtitles \
             this app cannot name is a film played without them, which is not the same fault as a \
             film played with the wrong ones"
        );
        assert_eq!(
            spelled(&sidecar),
            None,
            "the refusal belongs to the spelling, so nothing that asks for one can be given one"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// The filter value is single-quoted; unquoted, the filtergraph eats the colon escape.
    /// Measured FFmpeg 9.0.2: `subtitles='D\:/dir/x.srt'` draws, `subtitles=D\:/dir/x.srt` does not
    /// (a bare `:` reaches the option parser as its separator).
    #[test]
    fn a_sidecar_is_named_inside_quotes_so_the_escape_survives() {
        let dir = std::env::temp_dir().join(format!("hl-quoted-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let sidecar = dir.join("episode.srt");
        std::fs::write(&sidecar, b"1\n").expect("a stand-in sidecar is writable");

        let filter = subtitle_filter(Some(&sidecar), None, None)
            .expect("a clip with a sidecar beside it has a subtitle filter to draw it with");

        assert!(
            filter.starts_with("subtitles='") && filter.ends_with("'"),
            "the value has to be quoted or the filtergraph parser eats the escape that protects \
             the drive colon, which is the difference between the two spellings: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// A sidecar beside the film is named by its own path, ignoring the caller's `track` (no `si=`).
    #[test]
    fn a_sidecar_beside_the_video_is_preferred_over_the_files_own_tracks() {
        let dir = std::env::temp_dir().join(format!("hl-sidecar-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let sidecar = dir.join("episode.srt");
        std::fs::write(&sidecar, b"1\n").expect("a stand-in sidecar is writable");

        // The sidecar is the probe's cached answer, handed in rather than looked up here (see
        // `video_probe.rs::probe_video_geometry`); this pins the filter's half of the arrangement.
        let filter = subtitle_filter(Some(&sidecar), None, Some(2))
            .expect("a sidecar is a subtitle file to show");

        assert!(
            filter.contains("episode.srt"),
            "the sidecar is what is drawn, not the file's own track: {filter}"
        );
        assert!(
            !filter.contains("si="),
            "a sidecar carries no streams of its own for a track to name — the whole of that file \
             is the subtitle — so the track the caller asked for has nothing to apply to: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// An unspellable sidecar falls through to the derived copy, never to the film itself.
    /// CONTRACT: spellable sidecar (present on disk) > derived copy for `track` > `None`; no copy ->
    /// `None` (see `the_films_own_track_is_never_named`).
    #[test]
    fn a_sidecar_that_cannot_be_spelled_falls_through_to_the_copy_of_the_films_own_track() {
        let dir = std::env::temp_dir().join(format!("hl-sidecar-fall-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");

        // Unspellable sidecar: the copy beneath it answers (no silent rename).
        let cut = dir.join("episode's cut.srt");
        std::fs::write(&cut, b"1\n").expect("a stand-in sidecar is writable");
        let copy = dir.join("sub1.ass");
        std::fs::write(&copy, b"[Script Info]\n").expect("a stand-in copy is writable");
        let copied = DerivedSubtitles {
            tracks: vec![None, Some(copy)],
            fonts: None,
        };

        let filter = subtitle_filter(Some(&cut), Some(&copied), Some(1))
            .expect("the copy beneath an unspellable sidecar is still a subtitle file to draw");

        assert!(
            !filter.contains(".srt"),
            "the sidecar here is named `episode's cut.srt`, whose apostrophe cannot be spelled, so a \
             filter naming it would open `episodes cut.srt` instead — quietly, and wrongly: {filter}"
        );
        assert!(
            filter.contains("sub1.ass"),
            "and the copy made out of the film is what answers instead: {filter}"
        );

        // No copy beneath it: no subtitles at all, never a filter naming the film.
        assert_eq!(
            subtitle_filter(Some(&cut), None, None),
            None,
            "an unspellable sidecar with nothing under it is no subtitles rather than the film"
        );

        // A spellable sidecar still outranks the copy — the fall-through is second choice.
        let plain = dir.join("plain.srt");
        std::fs::write(&plain, b"1\n").expect("a stand-in sidecar is writable");

        let filter = subtitle_filter(Some(&plain), Some(&copied), Some(1))
            .expect("a spellable sidecar is a subtitle file");

        assert!(
            filter.contains("plain.srt"),
            "a sidecar that can be named wins over the copy, as it always has: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// `track` selects which derived copy is named.
    ///
    /// WHY it survives: the player reports nothing about the track it chose, and every relaunch
    /// (seek, resize, track change) starts a new player, so this copy choice is the only place a
    /// track survives. UNIT: subtitle-relative index (0-based among subtitle streams) — the numbering
    /// the copies were written under (`subtitle_files.rs::extraction_args`).
    #[test]
    fn the_track_the_caller_names_is_the_copy_the_filter_is_given() {
        let dir = std::env::temp_dir().join(format!("hl-track-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let copies = ["sub0.ass", "sub1.ass", "sub2.srt"].map(|name| {
            let file = dir.join(name);
            std::fs::write(&file, b"[Script Info]\n").expect("a stand-in copy is writable");
            Some(file)
        });
        let copied = DerivedSubtitles {
            tracks: copies.to_vec(),
            fonts: None,
        };

        for chosen in 0..3 {
            let filter = subtitle_filter(None, Some(&copied), Some(chosen))
                .expect("a film with copies has a filter to draw them with");

            assert!(
                filter.contains(&format!("sub{chosen}.")),
                "the copy the caller chose is the one that has to be drawn, or the choice never \
                 left the bar: {chosen} chosen, got {filter}"
            );
        }

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// Out-of-range `track` falls back to track index 0, not to `None`.
    ///
    /// WHY: an out-of-range number is a stale cache value (probe answer is per file version), not a
    /// user choice; losing the chosen track beats losing subtitles.
    /// GOTCHA: fallback is index 0, not the first copied slot — slot 0 with no copy yields `None`.
    #[test]
    fn a_track_the_answer_does_not_carry_is_answered_with_the_first_copy_rather_than_with_nothing()
    {
        let dir = std::env::temp_dir().join(format!("hl-range-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let first = dir.join("sub0.ass");
        std::fs::write(&first, b"[Script Info]\n").expect("a stand-in copy is writable");
        let copied = DerivedSubtitles {
            tracks: vec![Some(first)],
            fonts: None,
        };

        for out_of_range in [1, 2, 7, usize::MAX] {
            let filter = subtitle_filter(None, Some(&copied), Some(out_of_range))
                .expect("a film with a copy keeps its subtitles whatever number the cache held");

            assert!(
                filter.contains("sub0.ass"),
                "`{out_of_range}` names no copy and the first copy answers for it: {filter}"
            );
        }

        // `track: None` takes the same index-0 path; `video_playback.rs` passes
        // `subtitle.or(streams.chosen())`, where `SubtitleStreams::chosen` is `Some(first)` only
        // when the file has subtitle streams.
        let filter =
            subtitle_filter(None, Some(&copied), None).expect("a film with a copy has a filter");
        assert!(
            filter.contains("sub0.ass"),
            "nothing chosen draws the first copy: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// The film itself is never named as a subtitle source, whatever the copy's state.
    ///
    /// GOTCHA: a `subtitles` filter pointed at the film streams the whole container before the first
    /// frame — measured 14 904 ms / 1 423 MB on a cold 1.4 GB MKV — against `VIDEO_START_WAIT_SECS`
    /// (10 s), so the preview is killed and (answer cached) stays broken. Copy still coming, copy
    /// failed, and no copy at all all mean no filter.
    #[test]
    fn the_films_own_track_is_never_named() {
        for (streams, track) in [(1usize, Some(0)), (2, Some(1)), (3, Some(2))] {
            assert_eq!(
                subtitle_filter(None, None, track),
                None,
                "a film with {streams} subtitle streams of its own and no small file to draw is a \
                 film played without subtitles: naming the film is the whole-container read that \
                 takes the preview down with it"
            );
        }

        // Nothing chosen (`None`) with no sidecar or copy is likewise no filter.
        assert_eq!(
            subtitle_filter(None, None, None),
            None,
            "no copy and no sidecar is no filter"
        );
    }

    /// A language-suffixed sidecar (`episode.en.srt`, `episode.eng.ass`) is found by `sidecar_for`
    /// and named by `subtitle_filter`.
    ///
    /// CONTRACT: `<stem>.<tag>.<ext>` with any tag length, matched only after the plain swap misses;
    /// codes are read off the filename, not a table (release codes are unbounded).
    /// WHY one folder read: measured 1.9 ms over 1200 files vs ~300 ms player launch; no tree walk.
    #[test]
    fn a_sidecar_named_for_its_language_is_drawn_rather_than_walked_past() {
        // `sidecar_for` gates on `subtitles_wanted()`; switch on so the folder read runs
        // (`VideoSubtitlesSetting` restores it on drop).
        let _setting = VideoSubtitlesSetting::stood_at(true);
        let dir = std::env::temp_dir().join(format!("hl-lang-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let video = dir.join("episode.mkv");
        std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
        let english = dir.join("episode.en.srt");
        std::fs::write(&english, b"1\n").expect("a stand-in sidecar is writable");

        let found = sidecar_for(&video);
        assert_eq!(
            found.as_deref(),
            Some(english.as_path()),
            "`episode.en.srt` is the spelling a release ships, and it has to be what is found: \
             {:?}",
            found
        );

        // The probe caches the sidecar answer and hands it to the launch
        // (`video_probe.rs::probe_video_geometry`); this pins the filter half separately.
        let filter = subtitle_filter(found.as_deref(), None, None)
            .expect("a sidecar carrying the language in its own name is still a sidecar");

        assert!(
            filter.contains("episode.en.srt"),
            "a sidecar the probe found has to be the file the filter names: {filter}"
        );
        assert!(
            !filter.contains("si="),
            "and it is still drawn as a whole file rather than as one of the video's own streams: \
             {filter}"
        );

        // Three-letter code (`eng`): pins that the match is not hard-coded to two letters.
        let video = dir.join("other.mkv");
        std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
        let longer = dir.join("other.eng.ass");
        std::fs::write(&longer, b"1\n").expect("a stand-in sidecar is writable");

        let found = sidecar_for(&video);
        let filter = subtitle_filter(found.as_deref(), None, None)
            .expect("a three-letter language code is the same case");

        assert_eq!(
            found.as_deref(),
            Some(longer.as_path()),
            "the code's length is not the question — whether the name carries one at all is: \
             {:?}",
            found
        );
        assert!(
            filter.contains("other.eng.ass"),
            "and it reaches the filter as a sidecar does: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// Plain `episode.srt` outranks `episode.en.srt` when both exist — the file every player reads;
    /// its answer must not depend on what else sits in the folder.
    #[test]
    fn the_plain_sidecar_still_wins_over_one_named_for_its_language() {
        // Gate on (`subtitles_wanted()`): the folder walk runs only with the switch on.
        let _setting = VideoSubtitlesSetting::stood_at(true);
        let dir = std::env::temp_dir().join(format!("hl-lang-priority-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let video = dir.join("episode.mkv");
        std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
        let plain = dir.join("episode.srt");
        std::fs::write(&plain, b"1\n").expect("a stand-in sidecar is writable");
        std::fs::write(dir.join("episode.en.srt"), b"1\n").expect("a stand-in sidecar is writable");

        let found = sidecar_for(&video);
        let filter = subtitle_filter(found.as_deref(), None, None).expect("a sidecar is a sidecar");

        assert_eq!(
            found.as_deref(),
            Some(plain.as_path()),
            "`episode.srt` is the one every tool on this machine reads, so it is asked for first \
             and the answer must not depend on what else is in the folder: {:?}",
            found
        );
        assert!(
            filter.contains("episode.srt") && !filter.contains("episode.en.srt"),
            "and the filter names the answer it is handed and nothing else: {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// `sidecar_for` boundaries: a sidecar in another folder is not this film's, and
    /// `episode.mkv.srt` (appended extension) is not a sidecar.
    ///
    /// GOTCHA: `episode.mkv.srt` has the wider rule's shape but its tag `mkv` equals the video's own
    /// extension, so it is rejected (no player reads the appended form); no tree walk either.
    #[test]
    fn a_sidecar_is_only_the_one_beside_the_video_and_never_the_video_s_own_name_appended() {
        // Gate on (`subtitles_wanted()`): the folder walk runs only with the switch on.
        let _setting = VideoSubtitlesSetting::stood_at(true);
        let dir = std::env::temp_dir().join(format!("hl-lang-bounds-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let elsewhere = dir.join("other-folder");
        std::fs::create_dir_all(&elsewhere).expect("a scratch folder is creatable");

        // Appended spelling `episode.mkv.srt`: same shape as `<stem>.<tag>.<ext>`, must be rejected.
        let video = dir.join("episode.mkv");
        std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
        std::fs::write(dir.join("episode.mkv.srt"), b"1\n")
            .expect("a stand-in sidecar is writable");

        let found = sidecar_for(&video);
        assert_eq!(
            found, None,
            "`episode.mkv.srt` is not read by any player, so drawing it would be drawing a file \
             the user did not mean — and the video's own extension after the dot is what tells the \
             two apart"
        );
        assert_eq!(
            subtitle_filter(found.as_deref(), None, None),
            None,
            "and with nothing found and no streams of its own, the film is drawn without subtitles"
        );

        // Sidecar in another folder, exactly named: not found, and no recursive walk (a hover must
        // not cost a tree; another film's sidecar is not this film's subtitles).
        let video = dir.join("lonely.mkv");
        std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
        std::fs::write(elsewhere.join("lonely.en.srt"), b"1\n").expect("a sidecar is writable");

        assert_eq!(
            sidecar_for(&video),
            None,
            "a subtitle file in a different folder is not this film's subtitles, and looking for one \
             would put a directory walk on the thread that has to keep answering Explorer"
        );
        assert_eq!(
            subtitle_filter(None, None, None),
            None,
            "so the filter below it is built from nothing, which is the only answer that leaves the \
             film playing"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// No sidecar and no derived copy -> `subtitle_filter` returns `None` (film plays unfiltered).
    #[test]
    fn a_video_with_no_subtitles_anywhere_is_given_no_subtitle_filter() {
        // Gate on (`subtitles_wanted()`): the folder walk runs and answers nothing.
        let _setting = VideoSubtitlesSetting::stood_at(true);
        let dir = std::env::temp_dir().join(format!("hl-none-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let video = dir.join("silent.mkv");
        std::fs::write(&video, b"not really a video").expect("a stand-in file is writable");

        assert_eq!(
            subtitle_filter(sidecar_for(&video).as_deref(), None, Some(0)),
            None,
            "a filter naming a file that is not there is a filter that fails to load"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// While own-track copies are still being written, `subtitle_filter` returns `None` (fast hover,
    /// no subtitles) rather than naming the film.
    ///
    /// WHY: naming the film streamed the whole container before the first frame — measured cold
    /// 14 904 ms / 1 423 MB on a 1.4 GB episode, over `VIDEO_START_WAIT_SECS`. The first hover after
    /// the one pass finishes draws the copies (`subtitle_files.rs`).
    #[test]
    fn a_film_whose_own_tracks_are_still_being_copied_is_drawn_without_subtitles() {
        assert_eq!(
            subtitle_filter(None, None, Some(0)),
            None,
            "naming the film is the read this exists to take off the hover, so a copy that is \
             still coming means no filter this time rather than the slow one"
        );
    }

    /// After the one copy pass fails, the film still plays without subtitles — never from its own
    /// track.
    ///
    /// The failure is recorded in the probe answer (`subtitle_extraction_failed`): no second request
    /// until the next run, and never the whole-container read — 14 904 ms overruns
    /// `VIDEO_START_WAIT_SECS` (10 s), killing the preview on every hover.
    /// XREF: `the_films_own_track_is_never_named`.
    #[test]
    fn a_film_whose_copy_has_failed_is_still_drawn_without_subtitles() {
        assert_eq!(
            subtitle_filter(None, None, Some(1)),
            None,
            "the film's own track would stream the whole container before a first frame — measured \
             at 14 904 ms — so a failed copy is a film played without subtitles, and the preview is \
             never the thing that is lost"
        );
    }

    /// A derived copy is drawn as a whole file (no `si=`), with `fontsdir=` when the container's own
    /// fonts were dumped beside it — keeps embedded-track styling without opening the film.
    #[test]
    fn a_copied_track_is_drawn_with_its_fonts_and_no_track_number() {
        let dir = std::env::temp_dir().join(format!("hl-copied-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
        let ass = dir.join("sub0.ass");
        std::fs::write(&ass, b"[Script Info]\n").expect("a stand-in copy is writable");
        let fonts = dir.join("fonts");
        std::fs::create_dir_all(&fonts).expect("the fonts folder for this test is creatable");
        std::fs::write(fonts.join("font0.ttf"), b"stand-in").expect("a stand-in font is writable");

        let copied = DerivedSubtitles {
            tracks: vec![Some(ass.clone())],
            fonts: Some(fonts),
        };
        let filter = subtitle_filter(None, Some(&copied), None)
            .expect("a copied track is a subtitle file to draw");

        assert!(
            filter.contains("sub0.ass"),
            "the copied file is what is opened, not the film: {filter}"
        );
        assert!(
            filter.contains("fontsdir="),
            "the container's own fonts are named beside it, or the styles are drawn with the \
             faces the machine happens to have: {filter}"
        );
        assert!(
            !filter.contains("si="),
            "a copied track is a whole file with no streams of its own, exactly as a sidecar is: \
             {filter}"
        );

        // No dumped container fonts: no `fontsdir=`.
        let copied = DerivedSubtitles {
            tracks: vec![Some(ass)],
            fonts: None,
        };
        let filter = subtitle_filter(None, Some(&copied), None)
            .expect("a copied track is a subtitle file to draw with or without its fonts");

        assert!(
            !filter.contains("fontsdir="),
            "a `fontsdir` naming a folder that holds nothing is an argument that says nothing: \
             {filter}"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// A sidecar that vanished after the probe is not named (`is_file()` check in `subtitle_filter`);
    /// a derived copy answers, else `None`.
    /// GOTCHA: a filter naming a missing file fails to load and takes the preview down with it.
    #[test]
    fn a_sidecar_that_went_away_is_not_named() {
        let dir = std::env::temp_dir().join(format!("hl-stale-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");

        // Probe saw `episode.srt`; it is now gone, so `sub0.ass` answers instead.
        let missing = dir.join("episode.srt");
        let ass = dir.join("sub0.ass");
        std::fs::write(&ass, b"[Script Info]\n").expect("a stand-in copy is writable");
        let copied = DerivedSubtitles {
            tracks: vec![Some(ass)],
            fonts: None,
        };
        let filter = subtitle_filter(Some(&missing), Some(&copied), Some(0))
            .expect("the copied track is still a subtitle file to draw");

        assert!(
            filter.contains("sub0.ass"),
            "the copied track answers where the sidecar used to: {filter}"
        );
        assert!(
            !filter.contains("episode.srt"),
            "the stale path must not be named: a filter naming a file that is not there fails to \
             load and the preview never appears: {filter}"
        );

        // Gone with nothing else to draw: `None`, never the film (see
        // `the_films_own_track_is_never_named`).
        assert_eq!(
            subtitle_filter(Some(&missing), None, Some(0)),
            None,
            "a sidecar that is not there is not a sidecar, and nothing else is drawn while the \
             film's own copy is coming"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// `hover_focus_switch`: `--focus-on=never` if parsed, else `--focus-on-open=no`, else `None`.
    ///
    /// GOTCHA: an unknown `--focus-on*` flag fails mpv's start, so a build parsing neither must be
    /// asked for nothing.
    #[test]
    fn a_hover_asks_for_the_focus_switch_the_build_parses_and_nothing_where_it_parses_neither() {
        assert_eq!(
            hover_focus_switch(FocusOnSupport::Never),
            Some("--focus-on=never"),
            "the current spelling, where the installed build parses it"
        );
        assert_eq!(
            hover_focus_switch(FocusOnSupport::OpenOnly),
            Some("--focus-on-open=no"),
            "and the older one where that is the one it knows"
        );
        assert_eq!(
            hover_focus_switch(FocusOnSupport::Neither),
            None,
            "a build that parses neither is asked for nothing, rather than for a flag it would \
             refuse and refuse the whole launch with"
        );
    }

    /// Full untraced `mpv_args` argv: byte-for-byte the pre-trace command line (no `--terminal`, no
    /// `--msg-level`, no `--start` at 0, no `--focus-on*` — that switch is appended after `mpv_args`
    /// by `video_playback.rs::start_mpv_video_playback` / `mpv_resident.rs`).
    #[test]
    fn the_mpv_route_is_launched_with_the_command_line_the_spec_settles_on() {
        assert_eq!(
            mpv_args(
                Path::new("films/episode.mkv"),
                10,
                20,
                640,
                360,
                0.0,
                false,
                80,
                None,
                true,
                true,
                Some(Path::new("scratch/mpv-input.conf")),
                IPC,
                false,
                true,
                false,
            ),
            [
                "films/episode.mkv",
                "--no-config",
                "--no-input-default-bindings",
                "--input-conf=scratch/mpv-input.conf",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=640x360+10+20",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=80",
                IPC_ARG,
            ],
            "the film, then the configuration off, the mouse off, the chrome off, the order it is\
             held up in, the box, the video output being measured, the three Direct3D options \
             and the level — the output is named at all only as a measurement, and no \
             `--start` is asked for at the beginning of a file (see `mpv_args`). This is the\
             argv of a run without `RHP_PLAYBACK_TRACE`, byte for byte: the two flags a traced\
             launch adds are the whole of what the trace changes about a command line"
        );
    }

    /// Tracing adds exactly two flags after `--no-config`: `--terminal=yes` and
    /// `--msg-level=all=warn,ao=v,audio=v`; the rest is the untraced argv in the same order (pinned by
    /// the test above; `playback_trace::asked` is one cached atomic read).
    #[test]
    fn a_traced_launch_is_the_untraced_command_line_plus_the_two_log_flags() {
        let launch = |traced| {
            mpv_args(
                Path::new("films/episode.mkv"),
                10,
                20,
                640,
                360,
                0.0,
                false,
                80,
                None,
                true,
                true,
                Some(Path::new("scratch/mpv-input.conf")),
                IPC,
                false,
                true,
                traced,
            )
        };

        let untraced = launch(false);
        assert!(
            !untraced
                .iter()
                .any(|arg| arg.starts_with("--terminal") || arg.starts_with("--msg-level")),
            "an untraced launch is given neither flag: {untraced:?}"
        );

        let mut traced = untraced.clone();
        traced.insert(2, "--terminal=yes".to_string());
        traced.insert(3, "--msg-level=all=warn,ao=v,audio=v".to_string());
        assert_eq!(
            launch(true),
            traced,
            "a traced launch is the untraced command line with the two log flags after \
             `--no-config`, and nothing else"
        );
    }

    /// Traced `--msg-level` is `all=warn,ao=v,audio=v`: a refused audio device is reported only at
    /// `ao` and `audio` verbosity (three captured silent-film traces had the state and no reason);
    /// `all=warn` stays as the ceiling for every other module.
    /// UNIT: mpv syntax, comma-separated `module=level`; exactly one `--msg-level` argument.
    #[test]
    fn a_traced_launch_asks_the_audio_output_and_the_audio_filter_what_would_not_open() {
        let traced = mpv_args(
            Path::new("a.mkv"),
            0,
            0,
            640,
            360,
            0.0,
            false,
            80,
            None,
            true,
            true,
            None,
            IPC,
            false,
            true,
            true,
        );
        let level = traced
            .iter()
            .find(|arg| arg.starts_with("--msg-level"))
            .map(String::as_str)
            .expect("a traced launch is given a level at all");
        assert_eq!(
            level, "--msg-level=all=warn,ao=v,audio=v",
            "the audio output and the audio filter are the two modules a refused device speaks \
             through, so they are at `v` and everything else stays at `warn`"
        );
        assert_eq!(
            traced
                .iter()
                .filter(|arg| arg.starts_with("--msg-level"))
                .count(),
            1,
            "and the level is written once: a second spelling of one decision is a launch whose \
             verbosity is read out of the order of two flags"
        );
    }

    /// `flip=true` (thumbnail road) emits `--d3d11-flip=yes`; the knob is the only caller that asks
    /// for it (bitblt is the default, see `mpv_args`).
    /// WHY only there: a top-level player window shown via a DWM thumbnail has its buffer scaled to
    /// the client area by the compositor, so the picture fills the window without relying on mpv
    /// catching `WM_SIZE` (`pin_film_thumbnail.rs`).
    #[test]
    fn the_flip_model_swapchain_is_asked_for_only_on_the_thumbnail_road() {
        let with_flip = mpv_args(
            Path::new("a.mkv"),
            0,
            0,
            640,
            360,
            0.0,
            false,
            80,
            None,
            true,
            true,
            None,
            IPC,
            true,
            false,
            false,
        );
        assert!(
            with_flip.iter().any(|arg| arg == "--d3d11-flip=yes"),
            "a player that makes a window of its own on the thumbnail road is asked for the flip \
             model when the knob is on: {with_flip:?}"
        );
    }

    /// `RHP_THUMBNAIL_FLIP` knob: exactly `"1"` is on; any other value or unset is the default road.
    #[test]
    fn the_flip_knob_is_on_for_one_and_off_for_everything_else() {
        assert_eq!(THUMBNAIL_FLIP_VARIABLE, "RHP_THUMBNAIL_FLIP");
        assert!(!thumbnail_flip_from(None));
        assert!(thumbnail_flip_from(Some(std::ffi::OsStr::new("1"))));
        assert!(!thumbnail_flip_from(Some(std::ffi::OsStr::new("0"))));
        assert!(!thumbnail_flip_from(Some(std::ffi::OsStr::new("yes"))));
        assert!(!thumbnail_flip_from(Some(std::ffi::OsStr::new(""))));
    }

    /// `the_thumbnail_swapchain_flip(asked, invisible) == asked && !invisible`.
    /// GOTCHA: a layered window cannot have a flip-model swapchain, so the invisible road forces
    /// bitblt whatever the knob says; `video_playback.rs::start_mpv_video_playback` traces the knob
    /// as overruled (a knob nobody can read back is a run nobody can compare).
    #[test]
    fn a_layered_source_is_never_asked_for_the_flip_model_whatever_the_knob_says() {
        assert!(!the_thumbnail_swapchain_flip(false, true));
        assert!(!the_thumbnail_swapchain_flip(false, false));
        assert!(
            the_thumbnail_swapchain_flip(true, false),
            "a visible source with the knob on is the run the knob is for"
        );
        assert!(
            !the_thumbnail_swapchain_flip(true, true),
            "and an invisible one cannot have the model at all"
        );
    }

    /// `--window-dragging=no` is always present, even when the input flags are dropped.
    ///
    /// WHY: mpv defaults `--window-dragging=yes`, so it would move its own window with the left
    /// button while this app carries the pin — two writers of one position (the "magnet" borders).
    /// The pin band/click-through is about where mpv's window happens to be; this refusal is not.
    /// Asserted apart from the full-argv test because the two input flags drop together when the
    /// binding file cannot be written (see `MPV_PAUSE_BINDING`).
    #[test]
    fn an_mpv_player_is_launched_told_not_to_drag_its_own_window() {
        let args = mpv_args(
            Path::new("a.mkv"),
            0,
            0,
            8,
            8,
            0.0,
            false,
            100,
            None,
            true,
            true,
            None,
            IPC,
            false,
            true,
            false,
        );
        assert!(
            args.iter().any(|arg| arg == "--window-dragging=no"),
            "mpv drags its own window with the left button by default, so a launch that leaves it \
             at mpv's default leaves a second writer of the position this app is carrying: the \
             film would be moved by the hand and put back by the app every tick, which is the \
             magnet the left and right borders were reported as; the launch was {args:?}"
        );
    }

    /// `video_subtitles` off: mpv gets `--sid=no` + `--sub-auto=no` (selects nothing, loads no
    /// sidecars) rather than being left to pick the film's own track.
    #[test]
    fn an_mpv_video_is_shown_without_subtitles_where_the_row_is_off() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                0.0,
                false,
                100,
                None,
                true,
                false,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sid=no",
                "--sub-auto=no",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=100",
                IPC_ARG,
            ],
            "with the row off nothing is shown and nothing is looked for: `--sid=no` selects no \
             track at all, embedded or beside the film, and `--sub-auto=no` keeps the sidecar \
             beside the film from being read as one in the first place"
        );
    }

    /// `hw_accel=false` -> `--hwdec=no` (software/core); `true` -> `--hwdec=auto` (mpv's own safe
    /// list + fallback; see `video_hw_accel_wanted`).
    #[test]
    fn an_mpv_video_is_decoded_on_the_card_only_where_the_switch_says_so() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                0.0,
                false,
                50,
                None,
                false,
                true,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=no",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=50",
                IPC_ARG,
            ],
            "the switch off is the whole of the answer: mpv is asked for no device at all rather \
             than for one this app measured, and every other flag is the one the default launch \
             carries"
        );
    }

    /// Volume 0 on mpv -> `--aid=no` (no audio track; decoder saved the soundtrack) and no `--af`
    /// even with a measured gain; matches ffplay's `-an` form (see `AudioForm`).
    #[test]
    fn a_muted_mpv_video_is_given_no_audio_and_no_filter() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                0.0,
                false,
                0,
                Some(2.5),
                true,
                true,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--aid=no",
                IPC_ARG,
            ],
            "a muted film is a film with its audio turned off, which saves the decoder the whole \
             soundtrack, and a gain for a soundtrack nothing will play is a filter nothing asked \
             for"
        );
    }

    /// Measured gain with `Normalize` on reaches mpv as `--af=lavfi=[volume=2.5000]`, the same
    /// libavfilter `volume` filter ffplay applies, beside `--volume=100` (the two multiply).
    ///
    /// WHY named through `lavfi=`: `--af=volume=` reaches the filter only via mpv's automatic bridge,
    /// which the manual says neither verifies arguments nor supports help output; `lavfi=[volume=…]`
    /// is the manual's documented spelling (checked against mpv's manual and `filters/f_lavfi.c`).
    #[test]
    fn a_measured_gain_reaches_mpv_as_the_libavfilter_volume_filter() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                0.0,
                false,
                100,
                Some(2.5),
                true,
                true,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=100",
                "--af=lavfi=[volume=2.5000]",
                IPC_ARG,
            ],
            "the gain is the filter ffplay is given the same gain through, and `--volume=100` \
             stands beside it as the level the two multiply with"
        );
    }

    /// `start > 0` -> `--start=<secs:.3>` (3-decimal precision, same as the ffplay route).
    #[test]
    fn an_mpv_video_begun_at_a_second_is_asked_for_that_second() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                12.5,
                false,
                100,
                None,
                true,
                true,
                None,
                IPC,
            false,
            true,
            false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--start=12.500",
                "--volume=100",
                IPC_ARG,
            ],
            "the second a pinned bar was dragged to is what the relaunch asks mpv for, at the same \
             precision the ffplay route writes it in"
        );
    }

    /// `hold=true` (pin handover from a frozen hover frame) adds `--hr-seek=yes` and `--pause`:
    /// exact seek, then stands on that frame until `pin_film_host.rs::settle_pin_handover` releases
    /// it. `hold=false` adds neither; ordinary launches are unchanged.
    #[test]
    fn a_player_begun_on_a_frozen_frame_is_held_there_and_seeks_to_it_exactly() {
        let held = mpv_args(
            Path::new("a.mkv"),
            0,
            0,
            8,
            8,
            12.5,
            true,
            100,
            None,
            true,
            true,
            None,
            IPC,
            false,
            true,
            false,
        );
        assert!(
            held.contains(&"--start=12.500".to_string()),
            "the frame to stand on is named: {held:?}"
        );
        assert!(
            held.contains(&"--hr-seek=yes".to_string()),
            "and the seek is exact rather than to the keyframe before it, or the pin opens on a \
             frame the hover was never showing: {held:?}"
        );
        assert!(
            held.contains(&"--pause".to_string()),
            "and the player stands there rather than playing off the frame the hover froze on \
             before the handover can ask for it: {held:?}"
        );

        let playing = mpv_args(
            Path::new("a.mkv"),
            0,
            0,
            8,
            8,
            12.5,
            false,
            100,
            None,
            true,
            true,
            None,
            IPC,
            false,
            true,
            false,
        );
        assert!(
            !playing
                .iter()
                .any(|arg| arg == "--hr-seek=yes" || arg == "--pause"),
            "and a player begun to play from a second is given neither: {playing:?}"
        );
    }

    /// Negative coordinates are passed as `+{x}+{y}` keeping the sign (`+-100`, never `-100`): mpv
    /// reads a bare `-100` as a distance from the right/bottom display edge.
    /// Measured mpv 0.41.0, primary 3440x1440, second at (3440,-2160), box (3540,-2060):
    /// `--geometry=400x300+3540+-2060` lands on the second display; `--geometry=400x300` centres on
    /// the primary at (1520,570) — the regression this pins.
    #[test]
    fn an_mpv_video_on_a_monitor_left_of_the_primary_one_is_asked_for_its_own_box() {
        for (x, y, which) in [(-100, 20, "left of the primary"), (20, -100, "above it")] {
            let geometry = format!("--geometry=640x360+{x}+{y}");
            assert_eq!(
                mpv_args(
                    Path::new("a.mkv"),
                    x,
                    y,
                    640,
                    360,
                    0.0,
                    false,
                    100,
                    None,
                    true,
                    true,
                    None,
                    IPC,
                    false,
                    true,
                    false,
                ),
                [
                    "a.mkv",
                    "--no-config",
                    "--no-osc",
                    "--no-border",
                    "--window-dragging=no",
                    "--ontop",
                    &geometry,
                    "--vo=gpu-next",
                    "--gpu-api=d3d11",
                    "--d3d11-flip=no",
                    "--hwdec=auto",
                    "--sub-auto=fuzzy",
                    "--keep-open=yes",
                    "--keep-open-pause=no",
                    "--demuxer-max-bytes=64MiB",
                    "--demuxer-max-back-bytes=16MiB",
                    "--vd-lavc-threads=4",
                    "--volume=100",
                    IPC_ARG,
                ],
                "a box {which} is asked for as the box it is, negative coordinate and all"
            );
        }

        // Non-negative coords use the same `+x+y` spelling (`+0+0` = primary origin); one format.
        assert!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                640,
                360,
                0.0,
                false,
                100,
                None,
                true,
                true,
                None,
                IPC,
                false,
                true,
                false,
            )
            .contains(&"--geometry=640x360+0+0".to_string()),
            "a box at the primary display's own origin is passed as it stands"
        );
    }

    /// `mpv_box_size` on a display whose scale is not the primary's, and the argv it produces.
    ///
    /// Regression: a window born on the primary's scale and moved to a 200% display is rescaled by
    /// Windows (`WM_DPICHANGED`, mpv takes the suggested rect) to 2x the box; the tick corrected it
    /// a moment later. Measurements behind the division are in `mpv_box_size`'s doc — the
    /// `GetWindowRect` trace cannot be a test (needs a second display, player window and pointer).
    #[test]
    fn a_box_on_a_scaled_display_is_asked_for_on_the_scale_of_the_display_the_window_is_born_on() {
        // Hover fit of a 3840x2160 room beside the pointer on a 200% display + 96 DPI primary:
        // layout places 2864x1611; mpv is told that box in primary-scale units.
        let (asked_w, asked_h) = mpv_box_size(2864, 1611, 192, 96);
        assert_eq!(
            (asked_w, asked_h),
            (1432, 806),
            "the window comes out at the size asked for times the display's scale over the \
             primary's, so the box is asked for at that share of itself"
        );
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                4416,
                -2160,
                asked_w,
                asked_h,
                0.0,
                false,
                100,
                None,
                true,
                true,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=1432x806+4416+-2160",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=100",
                IPC_ARG,
            ],
            "the box the layout placed is 2864x1611 and the box mpv is given for it is that size \
             on the primary's scale; the position is the box's own, because Windows keeps a \
             window's top-left corner where a DPI change finds it (measured)"
        );

        // Same-scale displays pass the box through unchanged (every one-scale machine).
        assert_eq!(mpv_box_size(1720, 967, 96, 96), (1720, 967));
        assert_eq!(mpv_box_size(480, 270, 144, 144), (480, 270));

        // Display scaled below the primary (96 vs 192): the division runs the other way (the window
        // would come out smaller than the box).
        assert_eq!(mpv_box_size(960, 540, 96, 192), (1920, 1080));

        // Odd sizes land a pixel out by rounding (`967 -> 484`); the tick later asserts the box
        // itself (`video_playback.rs::ensure_video_window_topmost`) — the trade `mpv_box_size` notes.
        assert_eq!(mpv_box_size(1720, 967, 192, 96), (860, 484));
        assert_eq!(mpv_box_size(480, 270, 192, 96), (240, 135));
    }

    /// `input_conf=None` (binding file could not be written) drops both input flags.
    ///
    /// `--input-conf` alone leaves mpv's built-in mouse bindings (hover gets a live mouse);
    /// `--no-input-default-bindings` alone removes `p` (pin cannot pause). Both or neither.
    #[test]
    fn a_binding_file_that_could_not_be_written_drops_both_input_flags() {
        assert_eq!(
            mpv_args(
                Path::new("a.mkv"),
                0,
                0,
                8,
                8,
                0.0,
                false,
                100,
                None,
                true,
                true,
                None,
                IPC,
                false,
                true,
                false,
            ),
            [
                "a.mkv",
                "--no-config",
                "--no-osc",
                "--no-border",
                "--window-dragging=no",
                "--ontop",
                "--geometry=8x8+0+0",
                "--vo=gpu-next",
                "--gpu-api=d3d11",
                "--d3d11-flip=no",
                "--hwdec=auto",
                "--sub-auto=fuzzy",
                "--keep-open=yes",
                "--keep-open-pause=no",
                "--demuxer-max-bytes=64MiB",
                "--demuxer-max-back-bytes=16MiB",
                "--vd-lavc-threads=4",
                "--volume=100",
                IPC_ARG,
            ],
            "no file is no `--input-conf`, and mpv's own bindings stand rather than its bindings \
             minus every key — the two flags are dropped together or not at all"
        );
    }

    /// `write_input_conf`: `false` when the folder is missing; on success the file is exactly
    /// `MPV_PAUSE_BINDING` (`p cycle pause\n`, the key `VIDEO_PAUSE_KEY` posts).
    #[test]
    fn the_binding_file_holds_the_one_binding_and_a_write_that_fails_says_so() {
        let dir = std::env::temp_dir().join(format!("hl-mpv-conf-{}", std::process::id()));
        let file = dir.join("nested").join("mpv-input.conf");

        assert!(
            !write_input_conf(&file),
            "a file in a folder that is not there is a write that failed, and what that costs is \
             the pair of input flags rather than a player that will not start"
        );

        std::fs::create_dir_all(file.parent().expect("the folder the file is written into"))
            .expect("the scratch folder for this test is creatable");

        assert!(
            write_input_conf(&file),
            "and a write that lands says so, which is what the two flags are asked for"
        );
        assert_eq!(
            std::fs::read_to_string(&file).expect("the binding file is readable"),
            MPV_PAUSE_BINDING,
            "the file's whole content is the one binding"
        );
        assert_eq!(
            MPV_PAUSE_BINDING, "p cycle pause\n",
            "the key is the one the pin posts and mpv's own binding is the one that answers it \
             (see `VIDEO_PAUSE_KEY`)"
        );

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// `rewind_launch_seconds()` is `0.0` at every file length, and `rewind_due` fires within the
    /// margin at 8 s, 61 s, 600 s and 7200 s.
    ///
    /// WHY: ffplay seek keys are fixed increments (Down 60 s, Left 10 s) that clamp to 0 on a short
    /// clip (hiding the bug) but walk a 10-min film 10 -> 9 -> 8 min while the zeroed app clock reads
    /// 0; a bar 9 min off the picture is worse than none. See `rewind_launch_seconds`.
    #[test]
    fn a_loop_is_begun_again_at_the_beginning_whatever_the_length_of_the_file() {
        assert_eq!(
            rewind_launch_seconds(),
            0.0,
            "a loop that restarted anywhere but the beginning is a loop over the part of the film \
             nearest its end, and on a film longer than a seek step that is a walk backwards rather \
             than a repeat"
        );

        // Same start at every duration: pins that the answer is not a key step that happens to clamp
        // at 8 s.
        for duration in [8.0, 61.0, 600.0, 7_200.0] {
            let position = duration - REWIND_MARGIN_SECS / 2.0;

            assert!(
                rewind_due(true, Some(duration), position),
                "a film of {duration}s within the margin of its end is due a rewind"
            );
            assert_eq!(
                rewind_launch_seconds(),
                0.0,
                "and it goes to the beginning at {duration}s as it does at 8s: a key would move it \
                 sixty seconds back at 600s and ten at 61s, so the same code would be right on the \
                 short clip and wrong on the long one"
            );
        }
    }

    /// `loop_is_ours`: false at start 0 (ffplay `-loop 0` wraps itself), true when seeked (the loop
    /// must be taken away from ffplay, which would otherwise repeat from the seek point).
    #[test]
    fn only_a_player_was_seeked_is_the_loop_this_apps_to_give() {
        assert!(
            !loop_is_ours(false),
            "a player begun at the beginning wraps to the beginning on its own, and never exits out from under a hover"
        );
        assert!(
            loop_is_ours(true),
            "a player begun at a second of the file wraps to that second on its own, so the loop has to be taken away from it"
        );
    }

    /// `rewind_due`: fires within `REWIND_MARGIN_SECS` of a measured end; refuses mid-file, not
    /// playing, unmeasured duration, and duration <= margin (0.05 s).
    #[test]
    fn the_rewind_is_posted_short_of_the_end_and_only_for_a_file_that_has_one() {
        assert!(
            rewind_due(true, Some(8.0), 7.95),
            "a player within the margin of a measured end is sent back before it reaches it"
        );
        assert!(
            !rewind_due(true, Some(8.0), 4.0),
            "a player in the middle of the file is left playing it"
        );
        assert!(
            !rewind_due(false, Some(8.0), 7.95),
            "a held film is not rewound, because a hold that jumped to the beginning would be a hold that did nothing"
        );
        assert!(
            !rewind_due(true, None, 7.95),
            "a file whose length nothing has read has no end to be near, and a player at zero of it has nothing to be saved from"
        );
        assert!(
            !rewind_due(true, Some(0.05), 0.04),
            "a file shorter than the margin is every second inside it, so rewinding it would send the player back the instant it began"
        );
    }
}
