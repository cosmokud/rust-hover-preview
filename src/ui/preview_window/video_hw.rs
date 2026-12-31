//! Video routing and self-given film looping: mpv's hardware-decode switch, the app-owned loop
//! clock and rewind actions, engine choice resolution/latch, and the nominal HTML page box.

use super::*;

/// Whether mpv decodes video on the GPU: `config.video_hw_accel` AND `codecs::mpv_available()`.
///
/// CONTRACT: mpv's switch only — becomes `--hwdec=auto` / `--hwdec=no` in
/// `src/ui/preview_window/video_launch.rs::mpv_args`. FFmpeg's player is never given `-hwaccel`:
/// the flag brings up ffplay's Vulkan renderer and every candidate device dies of an access
/// violation in the graphics driver (recorded measurement;
/// `src/ui/preview_window/video_playback.rs::start_video_playback_where`).
/// CONTRACT: `false` without `mpv.exe` whatever `config.ini` holds (default is `true`, so old
/// configs carry a `true` that means nothing on an mpv-less machine).
/// XREF: tray row `Performance → Hardware Acceleration (MPV Only)`
/// (`src/shell/tray/commands/toggles.rs::toggle_video_hw_accel`). Read at launch, not per hover: a
/// playing film keeps the answer it was launched with; the resident is re-begun when its
/// `LaunchSignature` differs (`src/ui/preview_window/mpv_resident.rs::the_signature_still_stands`).
pub(super) fn video_hw_accel_wanted() -> bool {
    CONFIG
        .lock()
        .map(|config| config.video_hw_accel)
        .unwrap_or(DEFAULT_VIDEO_HW_ACCEL)
        && codecs::mpv_available()
}

/// Resolve the `mpv.exe` a launch runs: `chosen` while it is still a file, else `installs.first()`
/// (`codecs::resolve_mpv`); `None` only when neither exists.
///
/// `chosen` is `config.mpv_path`; empty or whitespace-only means unpicked and resolves like the
/// first install. Read at launch, never re-read for a playing film (see `video_hw_accel_wanted`).
pub(super) fn mpv_program(chosen: &str, installs: &[PathBuf]) -> Option<PathBuf> {
    let chosen = (!chosen.trim().is_empty()).then_some(Path::new(chosen));

    codecs::resolve_mpv(chosen, installs)
}

/// The `mpv.exe` for a bubble's side-read stream
/// (`src/ui/preview_window/bubble_stream.rs::stream_command`): same resolution as a launch
/// (`mpv_program`), deliberately no `codecs::mpv_available()` gate.
///
/// CONTRACT: `None` on a machine without mpv — caller's cue to decode with `ffmpeg.exe` instead.
/// WHY no availability gate: only reached when `video_route(path) == VideoRoute::Mpv`, which a
/// machine without mpv never takes; `codecs::mpv_installs()` is the same list a launch asks.
pub(super) fn mpv_program_for_the_stream() -> Option<PathBuf> {
    let chosen = CONFIG
        .lock()
        .map(|config| config.mpv_path.clone())
        .unwrap_or_default();

    mpv_program(&chosen, &codecs::mpv_installs())
}

/// A player whose loop this app gives itself: pid, file, player box, start second, duration, and
/// the moment the pass began.
///
/// Made by `src/ui/preview_window/video_playback.rs::note_player_started` when `our_loop`: every
/// mpv launch (mpv stays on its last frame instead of exiting, so its loop is always this app's)
/// and an ffplay relaunch begun past 0 (`video_launch::loop_is_ours(seeked)`). A hovered ffplay
/// begun at 0 loops via ffplay's own `-loop 0` and has no record.
/// WHY `path` + `content`: the non-mpv rewind is a relaunch (ffplay has no key that goes to the
/// beginning, `video_launch::rewind_launch_seconds` = 0.0), and a relaunch needs the file and the
/// box to place the replacement window, not just a pid.
/// UNIT: `from`/`duration` are seconds of the file; `at` is the pass origin. `duration: None`
/// (unmeasured) never wraps: `video_launch::rewind_due` refuses it.
pub(super) struct VideoLoop {
    /// The player this clock belongs to; every mutator and reader is pid-guarded so a replaced
    /// player's bookkeeping never touches the replacement's clock.
    pub(super) pid: u32,
    /// The file a relaunch rewind begins again; also matched by `video_loop_playhead`.
    pub(super) path: PathBuf,
    /// The box the replacement player's window fills: another program's window, so it is placed
    /// here rather than laid out by this app's own surface.
    pub(super) content: ScreenRegion,
    /// UNIT: file second this pass began at (`position()` adds elapsed time to it).
    pub(super) from: f64,
    /// UNIT: seconds; `None` for a file nothing measured (the loop never wraps then).
    pub(super) duration: Option<f64>,
    /// Pass origin; `position()` reads `from + at.elapsed().as_secs_f64()`.
    pub(super) at: Instant,
}

impl VideoLoop {
    /// Playhead of this pass, UNIT: seconds: `from + at.elapsed().as_secs_f64()` (no modulo).
    /// The only position a player that reports none can be measured by; same arithmetic as
    /// `src/ui/preview_window/pin_playback.rs::transport_clock`, which also wraps by `duration`.
    pub(super) fn position(&self) -> f64 {
        self.from + self.at.elapsed().as_secs_f64()
    }
}

/// The one self-given loop in the process, if any (poisoned lock = no record read or write).
///
/// Single slot: only one player is ever on screen. A relaunch begins the replacement via
/// `note_player_started`, which overwrites this slot; the outgoing player is parked until the
/// replacement arrives (`src/ui/preview_window/video_retire.rs::retire_replaced_player`). A
/// superseded hover's record is not worth keeping.
pub(super) static VIDEO_LOOP: Mutex<Option<VideoLoop>> = Mutex::new(None);

/// Record `pid`'s self-given loop, overwriting any earlier record; starts the clock at
/// `Instant::now()` from `from` seconds. Poisoned `VIDEO_LOOP` lock: no-op.
pub(super) fn note_video_loop(
    pid: u32,
    path: &Path,
    content: ScreenRegion,
    from: f64,
    duration: Option<f64>,
) {
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        *slot = Some(VideoLoop {
            pid,
            path: path.to_path_buf(),
            content,
            from,
            duration,
            at: Instant::now(),
        });
    }
}

/// Clear the loop record only when it still belongs to `pid`.
///
/// CONTRACT: pid-guarded — a stale pid (replaced player) never clears the replacement's record.
/// Caller: `src/ui/preview_window/video_playback.rs::note_player_started` for a launch whose loop
/// is not this app's (`!our_loop`).
pub(super) fn forget_video_loop(pid: u32) {
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if slot.as_ref().is_some_and(|loop_| loop_.pid == pid) {
            *slot = None;
        }
    }
}

/// Give the loop record of `pid` a length the player itself stated (`mpv_ipc::duration`), where
/// nothing on this side read the file's header.
///
/// CONTRACT: non-finite or `<= 0.0` durations are ignored; a duration `<= REWIND_MARGIN_SECS` also
/// never wraps (`video_launch::rewind_due` filters it). Only a record whose pid matches is updated
/// (a late reply for a replaced player is dropped).
/// WHY it matters: `video_launch::rewind_due` wraps `REWIND_MARGIN_SECS` (0.1 s) before a known
/// duration; with `duration: None` the loop never wraps. Caller:
/// `src/ui/preview_window/pin_playback.rs::settle_pin_duration` (once per mpv pid, when the probe
/// had no duration).
pub(super) fn note_the_loop_length(pid: u32, duration: f64) {
    if !(duration.is_finite() && duration > 0.0) {
        return;
    }

    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut().filter(|loop_| loop_.pid == pid) {
            loop_.duration = Some(duration);
        }
    }
}

/// Rebase the loop clock of `pid` onto now, the moment the player's window came up: the film
/// starts playing then, not at process spawn.
///
/// WHY: spawn -> first frame is 0.2–0.4 s on mpv 0.41.0 with `--hwdec=auto` (recorded
/// measurement) and the window is later still; a clock started at spawn reaches the pass end
/// early, and the rewind is posted `video_launch::REWIND_MARGIN_SECS` (0.1 s) before the end it
/// measures, so the film would pay that startup time off its tail every pass
/// (`video_launch::rewind_due`).
/// CONTRACT: pid-guarded; caller `src/ui/preview_window/event_loop.rs` on `PlayerWait::Arrived`.
pub(super) fn rebase_video_loop_clock(pid: u32) {
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut().filter(|loop_| loop_.pid == pid) {
            loop_.at = Instant::now();
        }
    }
}

/// Rebase the loop clock of `pid` onto `seconds` and now: an in-place seek or a released hold.
///
/// `seconds` (UNIT: seconds) is where the pass now plays from: `from = seconds`, `at = now`.
/// WHY: mpv's seek is a pipe command, not a relaunch
/// (`src/ui/preview_window/pin_playback.rs::seek_pinned_playback`), so its loop clock is not
/// restarted via `note_video_loop`; without this a seek near the end is read as a finished pass on
/// the next tick and wrapped to 0. A hold release has the same problem
/// (`pin_playback::toggle_pinned_playback`, `pin_film_host::settle_pin_handover`): the clock kept
/// counting through the hold.
/// CONTRACT: pid-guarded; poisoned lock or mismatch leaves the clock untouched.
pub(super) fn rebase_video_loop_clock_to(pid: u32, seconds: f64) {
    if let Ok(mut slot) = VIDEO_LOOP.lock() {
        if let Some(loop_) = slot.as_mut().filter(|loop_| loop_.pid == pid) {
            loop_.from = seconds;
            loop_.at = Instant::now();
        }
    }
}

/// Playhead of the loop record for `pid` + `path`, UNIT: seconds; `None` on no match or poisoned
/// lock.
/// The only position a player that reports none can be read at; asked on pin take-up so the pin's
/// bar and pass-end read start where the hovered film actually is, not at 0
/// (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`).
/// `None` for a player that loops itself (`video_launch::loop_is_ours` false -> no record), which
/// is what makes this safe to ask for any player.
pub(super) fn video_loop_playhead(pid: u32, path: &Path) -> Option<f64> {
    VIDEO_LOOP.lock().ok().and_then(|slot| {
        slot.as_ref()
            .filter(|loop_| loop_.pid == pid && loop_.path == path)
            .map(|loop_| loop_.position())
    })
}

/// Decision for `video_loop_tick` from one loop record (see `video_loop_action`).
pub(super) enum VideoLoopAction {
    /// Playing and not due for a wrap (looping off, or `video_launch::rewind_due` false).
    CarryOn,
    /// Held (`!playing`): rebase the record's clock onto the current position, begin nothing.
    Held,
    /// Begin the file again at `seconds` (UNIT: seconds) — pipe seek on mpv, relaunch otherwise.
    Rewind {
        path: PathBuf,
        content: ScreenRegion,
        seconds: f64,
    },
}

/// Decide what a tick does about a loop record, from the record + `playing` + `loops` alone.
/// WHY split from the tick: the tick performs a relaunch, this stays a pure testable decision.
/// ORDER: `!playing` -> `Held` (first refusal, even when looping is off); `!loops` -> `CarryOn`;
/// `!video_launch::rewind_due(true, duration, position)` -> `CarryOn`; else `Rewind` from
/// `video_launch::rewind_launch_seconds()` (0.0).
/// WHY `Held` rebases: a held film near its end would otherwise be rewound under the hold, and a
/// clock left counting through the hold turns a minute-long hold into "past its end" on release;
/// same correction as `src/ui/preview_window/pin_model.rs::PinTransport::released`.
/// GOTCHA: `loops` is asked live by the caller, never stored in the record: an mpv player adopted
/// by a pin is not begun again, so the hover's loop answer would leak into the pin (see
/// `video_playback::pin_video_loops`; `event_loop.rs` passes `pin_video_loops(film) ||
/// pin_video_pauses_at_the_top(film)`).
pub(super) fn video_loop_action(loop_: &VideoLoop, playing: bool, loops: bool) -> VideoLoopAction {
    if !playing {
        return VideoLoopAction::Held;
    }

    if !loops {
        return VideoLoopAction::CarryOn;
    }

    if !video_launch::rewind_due(true, loop_.duration, loop_.position()) {
        return VideoLoopAction::CarryOn;
    }

    VideoLoopAction::Rewind {
        path: loop_.path.clone(),
        content: loop_.content,
        seconds: video_launch::rewind_launch_seconds(),
    }
}

/// Tick action for the loop record matching `VIDEO_PID`: returns true iff the film was begun
/// again (mpv pipe seek, or a relaunch on the other routes).
///
/// CONTRACT: `false` when `VIDEO_PID == 0`, the `VIDEO_LOOP` lock is poisoned, or the record's pid
/// differs from `VIDEO_PID` (a replaced player's clock never rewinds its replacement).
/// ORDER (mpv arm, `slot` held throughout): `mpv_ipc::seek_absolute` ->
/// `pin_video_pauses_at_the_top` -> `mpv_ipc::set_paused` -> rebase `from`/`at` ->
/// `update_pin_transport` (`held`/`released`). Holding the lock across seek+rebase keeps a second
/// tick from reading the stale clock; the pipe write itself takes no `VIDEO_LOOP` lock.
/// ORDER (relaunch arm): `*slot = None; drop(slot);` BEFORE `restart_pinned_player` — beginning a
/// player re-locks `VIDEO_LOOP` via `video_playback::note_player_started` (`note_video_loop` /
/// `forget_video_loop`), so updating in place under the held lock would self-deadlock.
/// `loops` is the caller's wrap permission: `video_playback::pin_video_loops(film) ||
/// pin_video_pauses_at_the_top(film)` (`src/ui/preview_window/event_loop.rs` topmost tick).
pub(super) fn video_loop_tick(playing: bool, loops: bool) -> bool {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let Ok(mut slot) = VIDEO_LOOP.lock() else {
        return false;
    };
    let Some(loop_) = slot.as_mut().filter(|loop_| loop_.pid == pid && pid != 0) else {
        return false;
    };

    match video_loop_action(loop_, playing, loops) {
        VideoLoopAction::CarryOn => false,
        VideoLoopAction::Held => {
            // Rebase onto the second the film stands at: same arithmetic as `PinTransport::released`
            // on the transport's own clock (`from + elapsed`, restart at now).
            loop_.from = loop_.position();
            loop_.at = Instant::now();
            false
        }
        VideoLoopAction::Rewind {
            path,
            content,
            seconds,
        } => {
            // mpv wrap = pipe command, not a relaunch: the same process keeps playing, no window
            // comes down, and the clock is rebased in place (see `mpv_ipc::seek_absolute`).
            if video_route(&path) == VideoRoute::Mpv && mpv_ipc::seek_absolute(loop_.pid, seconds) {
                // GOTCHA: mpv's `seek` keeps the player's pause state, so the wrap must set it:
                // `End of File → Loop` resumes (`set_paused(pid, false)`); `End of File → Pause`
                // holds at the top (`pin_video_pauses_at_the_top`). A seek against a player stopped
                // at EOF restarts the whole chain and loses the picture (`hr-seek, skipping to
                // 0.000000`, `Reinit context to 320x240`, `first video frame after restart shown`,
                // mpv 0.41.0 log); when the seek lands a moment after the pass ended the film can be
                // left standing at its first frame (`playback restart complete @ 0.000000,
                // audio=playing, video=playing (paused)`, same log). A film held at its top is
                // resumed by the play press with one `set_paused(false)` and no seek
                // (`pin_playback::toggle_pinned_playback`).
                // The wrap runs a tenth of a second early (`video_launch::REWIND_MARGIN_SECS`), so
                // the film is still playing when taken back — the seek is the ordinary wrap, not a
                // restart of a stopped player.
                let at_the_top = pin_video_pauses_at_the_top(&path);
                mpv_ipc::set_paused(loop_.pid, at_the_top);
                loop_.from = seconds;
                loop_.at = Instant::now();
                // Move the pin's bar with the clock when the pin shows this path: a pipe wrap is not
                // a relaunch, so `transport.begun` never runs; without this the bar counts from the
                // take-up launch and stands a whole pass off the picture after the first wrap
                // (`transport.held(seconds)` / `released(seconds)`, same as
                // `rebase_video_loop_clock_to`).
                if pinned_path().as_deref() == Some(path.as_path()) {
                    update_pin_transport(|transport| {
                        if at_the_top {
                            transport.held(seconds)
                        } else {
                            transport.released(seconds)
                        }
                    });
                }
                return true;
            }

            *slot = None;
            drop(slot);

            // Non-mpv route or failed pipe write: relaunch from `seconds` (0.0 here) because ffplay
            // has no key that seeks to zero — its seek keys are fixed steps
            // (`video_launch::rewind_launch_seconds`). `holding = false`: the tick only rewinds a
            // playing film (`VideoLoopAction::Held` catches the rest).
            restart_pinned_player(&path, content, seconds, false, RestartReason::End);
            true
        }
    }
}

/// Which player route a video takes, or none: produced by `video_route`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum VideoRoute {
    /// Windows media engine, in-process, drawn into this app's own window/frame.
    MediaEngine,
    /// FFmpeg's `ffplay.exe` in its own window; seek/rewind relaunch it.
    Ffplay,
    /// mpv in its own window (shown directly or through the film host thumbnail); seek, pause and
    /// duration go over its JSON IPC pipe (`mpv_ipc`).
    Mpv,
    /// No eligible installed player can take the file (`resolve_video_engine` returned `None`),
    /// e.g. an `[ffmpeg]`-only name with no ffplay/mpv installed, or explicit `Native` with
    /// fallback off on a file the media engine is not named for or refuses. An answer, not an
    /// error: a file nothing plays has no preview.
    NoPreview,
}

/// Engine preference order `[Mpv, Ffmpeg, Native]`.
/// UNIT: order only: `Best` walks it whole when mpv is installed, explicit `Mpv` with fallback
/// falls through it, and the `Best`/`Hybrid` size rule filters mpv out (`resolve_video_engine`).
pub(super) const VIDEO_ENGINES: [VideoEngine; 3] =
    [VideoEngine::Mpv, VideoEngine::Ffmpeg, VideoEngine::Native];

/// Whether `path`'s name is claimed by the `[video]` list (`config.video_extensions`,
/// `video_formats::claims_video_name`); name gate of `named_for_the_media_engine`.
/// CONTRACT: poisoned `CONFIG` lock -> `false`; clones the list and drops `CONFIG`.
fn named_in_the_video_list(path: &Path) -> bool {
    let Ok(config) = CONFIG.lock() else {
        return false;
    };
    let extensions = config.video_extensions.clone();
    drop(config);
    video_formats::claims_video_name(path, &extensions)
}

/// Whether the Windows media engine will take `path`: name in `[video]`
/// (`named_in_the_video_list`) AND `video_player::plays(path)` (opens the file; memoized per
/// path+version in `src/readers/video_player/playback.rs::PLAYABLE`).
/// CONTRACT: an `[ffmpeg]`-only name never reaches `video_player::plays`.
/// Callers: `video_route` (`can_play` for `Native`) and
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry` (via `probe_runs_ffmpeg`: decides
/// whether FFmpeg's geometry passes still run for an explicit `Native`).
pub(super) fn named_for_the_media_engine(path: &Path) -> bool {
    named_in_the_video_list(path) && video_player::plays(path)
}

/// Decide which engine plays a video from the choice, fallback switch, machine (`installed`) and
/// file (`can_play`); `pixels` is UNIT: probed total pixels (`None` = unmeasured).
///
/// ORDER: a `choice` this machine cannot supply (`!installed(choice)`, e.g. a picked player since
/// removed) is replaced by `Best` first. `Best` with `installed(Mpv)` takes candidates
/// `VIDEO_ENGINES` (mpv first, wins whenever it can play, any weight, measured or not). `Best`
/// without mpv and `Hybrid` (fallback ignored) use the size rule:
/// `pixels.is_none_or(|p| p > VIDEO_FFMPEG_ABOVE_PIXELS)` prefers `Ffmpeg`, else `Native`,
/// followed by the other of the pair only (mpv excluded). Explicit `Mpv`/`Native`/`Ffmpeg`:
/// fallback off -> itself alone; fallback on -> itself then `VIDEO_ENGINES` minus chosen, so
/// `Native`/`Ffmpeg` reach the other of the pair and never mpv while chosen `Mpv` reaches both.
/// CONTRACT: candidates are filtered by `installed` in order, then the first whose `can_play` is
/// true is returned; `None` = no engine can take the file (`VideoRoute::NoPreview`).
/// XREF: `VideoEngine` (`src/config/config/setting_types.rs`); stub-driven tests in
/// `src/ui/preview_window/tests/video_engine.rs`.
pub(super) fn resolve_video_engine(
    choice: VideoEngine,
    fallback: bool,
    pixels: Option<u64>,
    installed: impl Fn(VideoEngine) -> bool,
    can_play: impl Fn(VideoEngine) -> bool,
) -> Option<VideoEngine> {
    // GOTCHA: a choice this machine cannot supply is ignored as `Best`; e.g. a picked mpv/ffplay
    // that has since been removed (`Mpv`/`Ffmpeg` tray rows are picker submenus and never greyed,
    // so a stale pick is reachable). `Best`/`Native` are always supplied; `Hybrid` needs ffplay.
    let choice = if !installed(choice) {
        VideoEngine::Best
    } else {
        choice
    };

    let mut candidates: Vec<VideoEngine> = match choice {
        // ORDER: mpv outright wherever installed — every film, any weight, measured or not. Without
        // mpv the size rule below answers as it always has.
        VideoEngine::Best if installed(VideoEngine::Mpv) => VIDEO_ENGINES.to_vec(),
        VideoEngine::Best | VideoEngine::Hybrid => {
            // Size rule: an unmeasured film (`None`) is handed over because `ffprobe` could not
            // weigh it and a forgiving player beats a box nothing draws into (see
            // `src/ui/preview_window/video_probe.rs::probe_video_geometry`). The filter keeps mpv
            // out; `candidates.retain` later drops Ffmpeg when ffplay is not installed.
            let handed_over = pixels.is_none_or(|pixels| pixels > VIDEO_FFMPEG_ABOVE_PIXELS);
            let prefer = if handed_over {
                VideoEngine::Ffmpeg
            } else {
                VideoEngine::Native
            };
            let mut list = vec![prefer];
            list.extend(
                VIDEO_ENGINES
                    .iter()
                    .copied()
                    .filter(|engine| *engine != prefer && *engine != VideoEngine::Mpv),
            );
            list
        }
        chosen if fallback => {
            let mut list = vec![chosen];
            // Explicit `Mpv`/`Native`/`Ffmpeg` with fallback on: itself, then the others in
            // `VIDEO_ENGINES` order. `Native`/`Ffmpeg` skip mpv (the pre-mpv fall-through pair);
            // chosen `Mpv` falls through to both.
            list.extend(VIDEO_ENGINES.iter().copied().filter(|engine| {
                *engine != chosen && (chosen == VideoEngine::Mpv || *engine != VideoEngine::Mpv)
            }));
            list
        }
        chosen => vec![chosen],
    };

    candidates.retain(|engine| installed(*engine));
    candidates.into_iter().find(|engine| can_play(*engine))
}

/// Route `path` on this machine: `engine_choice` -> `resolve_video_engine` over the live install
/// answers (`here`), the cached probed pixels (`video_probe::cached_video_source_pixels`; `None`
/// unmeasured) and the media-engine gate (`named_for_the_media_engine`).
/// CONTRACT: `video_player::plays` (opens the file) is asked only for a `Native` candidate; the
/// `[video]` name check always precedes it (`named_in_the_video_list`), so an `[ffmpeg]`-only name
/// never reaches the media engine.
/// GOTCHA: `can_play` is `false` for `Best`/`Hybrid` — they are rules, never candidates.
pub(super) fn video_route(path: &Path) -> VideoRoute {
    let (choice, fallback) = engine_choice();

    // Test seam: the two external players answer through `ffplay_is_here`/`mpv_is_here`
    // (`pin_install::stand_ffplay_in`/`stand_mpv_in`) so routes differing only by installed player
    // are testable; `Best`/`Native` are always installed, and `Hybrid`'s `VideoEngine::installed`
    // checks live `codecs::ffplay_available`, not the ffplay stand-in.
    let here = |engine: VideoEngine| match engine {
        VideoEngine::Ffmpeg => ffplay_is_here(),
        VideoEngine::Mpv => mpv_is_here(),
        VideoEngine::Best | VideoEngine::Native | VideoEngine::Hybrid => engine.installed(),
    };

    match resolve_video_engine(
        choice,
        fallback,
        cached_video_source_pixels(path),
        here,
        |engine| match engine {
            VideoEngine::Ffmpeg | VideoEngine::Mpv => here(engine),
            VideoEngine::Native => named_for_the_media_engine(path),
            VideoEngine::Best | VideoEngine::Hybrid => false,
        },
    ) {
        Some(VideoEngine::Ffmpeg) => VideoRoute::Ffplay,
        Some(VideoEngine::Mpv) => VideoRoute::Mpv,
        Some(VideoEngine::Native) => VideoRoute::MediaEngine,
        _ => VideoRoute::NoPreview,
    }
}

/// Engine choice in effect for routing: `(video_engine, video_engine_fallback)`.
/// CONTRACT: the latched choice once a preview has begun (`config::video_engine_in_effect` ->
/// `src/config/config/engines_in_effect.rs`), else the live config (before the first latch /
/// poisoned lock).
/// GOTCHA: deliberately not the live setting — a tray row moved mid-preview applies to the next
/// preview only (`latch_engines_for_the_preview`); every later question about the file on screen
/// (box change, maximize, gesture, seek, walk step) routes through here and must not switch
/// players mid-pass.
/// Test seam: `#[cfg(test)]` `VIDEO_ENGINE_STAND_IN` (`stand_video_engine_in`) overrides both
/// halves; WHY a separate seam: `stand_mpv_in` alone still inherits the run's `config.ini` choice
/// (`Native`/`Ffmpeg`/`Hybrid` fall-through never reaches mpv).
fn engine_choice() -> (VideoEngine, bool) {
    #[cfg(test)]
    if let Some(stood) = video_engine_choice_stand_in() {
        return stood;
    }

    crate::config::config::video_engine_in_effect()
}

/// Re-read the engine choices for a preview about to be built; drop probed video geometry when the
/// video choice (`video_engine` or `video_engine_fallback`) moved since the last latch.
/// ORDER/callers: only `src/ui/preview_window/event_loop.rs` — a hover (`Show`/`ShowKeyboard`) and
/// a pin pick whose path differs from `pinned_path()`. Every other question about the current file
/// reads the latched choice (`engines_in_effect`).
/// WHY drop at the latch, not at the tray row: geometry probed by FFprobe does not place a
/// media-engine preview (nor the reverse), while the preview still on screen keeps the box it was
/// built under (`src/ui/preview_window/video_probe.rs::forget_video_geometry`).
pub(super) fn latch_engines_for_the_preview() {
    if crate::config::config::latch_engines() {
        forget_video_geometry();
    }
}

/// Test seam: override the routed engine choice `(choice, fallback)` process-wide, or `None` to
/// restore config routing. One slot for the whole process: tests must restore `None` (same rule as
/// `stand_mpv_in`/`stand_ffplay_in` in `pin_install.rs`); poisoned lock is a no-op.
#[cfg(test)]
pub(super) fn stand_video_engine_in(choice: Option<(VideoEngine, bool)>) {
    if let Ok(mut held) = VIDEO_ENGINE_STAND_IN.lock() {
        *held = choice;
    }
}

/// Read the test stand-in slot (`VIDEO_ENGINE_STAND_IN`): `None` when unset or lock poisoned.
#[cfg(test)]
fn video_engine_choice_stand_in() -> Option<(VideoEngine, bool)> {
    VIDEO_ENGINE_STAND_IN.lock().ok().and_then(|held| *held)
}

/// Process-wide test slot behind `stand_video_engine_in` / `video_engine_choice_stand_in`.
#[cfg(test)]
static VIDEO_ENGINE_STAND_IN: Mutex<Option<(VideoEngine, bool)>> = Mutex::new(None);

/// Whether `path` routes to the Windows media engine: `video_route(path) ==
/// VideoRoute::MediaEngine`.
/// CONTRACT: `video_player::plays` is asked only when `Native` is a candidate (a route settling
/// on mpv or ffplay never opens the file); an `[ffmpeg]`-only name never reaches it
/// (`named_in_the_video_list`).
/// Production caller: `src/ui/preview_window/requests.rs::spawn_video_probe`, off the drawing
/// thread, warming `video_player::plays`'s per-path+version `PLAYABLE` memo so the replay, load
/// and pin pay a cache lookup. `video_player::plays` opens the file and builds a decoder chain
/// (`named_for_the_media_engine`) only for a `Native` candidate.
pub(super) fn media_engine_plays(path: &Path) -> bool {
    video_route(path) == VideoRoute::MediaEngine
}

/// Whether a player other than the media engine is installed to take a film the engine fails at;
/// gates the hover's picture-only retry (`video_player::retry_video_only`).
///
/// CONTRACT: `Mpv`/`Ffmpeg` -> `false` (hover retries picture-only instead of handing over);
/// `Native` -> `fallback && ffplay_is_here()`; `Best`/`Hybrid` -> `ffplay_is_here()` (the size
/// rule ignores the fallback switch — `resolve_video_engine`).
/// Caller: `src/ui/preview_window/event_loop.rs` native-video failure path (else
/// `video_player::mark_unplayable`).
pub(super) fn a_player_fallback_is_available() -> bool {
    let (choice, fallback) = engine_choice();
    let ffplay = super::pin_install::ffplay_is_here();

    match choice {
        VideoEngine::Native => fallback && ffplay,
        VideoEngine::Best | VideoEngine::Hybrid => ffplay,
        VideoEngine::Mpv | VideoEngine::Ffmpeg => false,
    }
}

/// Nominal HTML page box width, UNIT: pixels (`1280`, unscaled); the layout scales this box by
/// the `document_scale` display-room share (`preview_scale::scale_of_kind` -> `fit_reduced`).
pub(super) const HTML_PAGE_WIDTH: u32 = 1280;

/// Nominal HTML page box height, UNIT: pixels (`800`, unscaled); see `HTML_PAGE_WIDTH`.
pub(super) const HTML_PAGE_HEIGHT: u32 = 800;

/// The nominal box an engine-drawn HTML page is laid out in: `(HTML_PAGE_WIDTH, HTML_PAGE_HEIGHT)`
/// = `(1280, 800)`.
/// CONTRACT: no file read — WebView2 lays the page out inside the box it is given, so the file
/// has no measurable size. The layout scales this box by `document_scale`
/// (`preview_scale::scale_of_kind`: `PreviewType::Text` + `html_is_engine_drawn` ->
/// `fit_reduced(scales.document)`), so `Fit to Screen` is the display room and a sub-100 share
/// reduces it.
/// GOTCHA: engine-drawn HTML is excluded from the painted-text rule
/// (`hover_facts::HoverFacts::is_painted_page` -> `false`), keeping it off the app-painted text
/// box.
/// Callers: `dimensions.rs::{media_dimensions_of, media_dimensions_of_kind}`.
pub(super) fn html_page_box() -> (u32, u32) {
    (HTML_PAGE_WIDTH, HTML_PAGE_HEIGHT)
}
