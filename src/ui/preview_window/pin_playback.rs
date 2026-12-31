//! What the pin plays: playhead/duration reads, pause and hold (video, sound, played pictures),
//! seeking, subtitles, frame scrubbing, film-host adoption, and the relaunch machinery that swaps
//! a player without taking the picture off screen. Pin-window gestures never relaunch a player
//! (see `RestartReason`).

use super::pin_trace::{note_pin_trace, path_name};
use super::*;

/// Where a pinned preview's playhead is, in seconds.
/// ORDER: `transport.paused_at` first (a held or stopped player); else by `current_media_type()`:
/// `NativeVideo` -> `video_player::position()` (`Some(0.0)` when the engine answers nothing);
/// `Video` -> `transport_clock` (app clock over player start: neither player pushes a position
/// and the bar never asks mpv's pipe); other kinds -> `None`. Same source order as a sound card's
/// clock
/// (`audio_engine.rs::audio_clock`).
pub(super) fn pin_playhead(transport: &PinTransport) -> Option<f64> {
    if let Some(paused) = transport.paused_at {
        return Some(paused);
    }

    match current_media_type() {
        Some(MediaType::NativeVideo) => video_player::position().or(Some(0.0)),
        Some(MediaType::Video) => transport_clock(transport),
        _ => None,
    }
}

/// This app's playback clock for a transport, in seconds: `started` base wrapped modulo
/// `duration` when positive (`from + elapsed`, `% duration`); `None` without `started`.
///
/// `pin_playhead` for an unheld `Video`; the rebase source in
/// `video_retire.rs::settle_pending_hold` (`held(transport_clock())`), which is where a pending
/// hold lands on where the running player actually is rather than the relaunch's start second.
pub(super) fn transport_clock(transport: &PinTransport) -> Option<f64> {
    transport.started.map(|(at, from)| {
        let elapsed = from + at.elapsed().as_secs_f64();
        match transport.duration {
            Some(duration) if duration > 0.0 => elapsed % duration,
            _ => elapsed,
        }
    })
}

/// `pin_playhead` for the standing pin: reads `pin_state().pin()?.transport`; `None` with no pin
/// or a poisoned `PIN_STATE` lock.
/// Callers: `bubble_stream.rs::wanted_stream`, `pin_bubble.rs::grab_bubble_frame`,
/// `pin_film_thumbnail.rs::hand_the_picture_over` (seek picture line),
/// `begin_the_pinned_film_again_for_its_sound`, `step_pinned_subtitle`.
pub(super) fn pinned_playhead() -> Option<f64> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    pin_playhead(&pin.transport)
}

/// How long the pinned file plays, in seconds: `transport.duration` (probe length, played
/// picture's `src/formats/animation_frames.rs::timeline` seconds, or mpv's
/// `settle_pin_duration` fill), else `video_player::duration()` when the kind is `NativeVideo`;
/// `None` with neither.
///
/// No external player is asked here: the bar is drawn from a paint, and a pipe round-trip on the
/// paint path costs a frame. mpv's length is asked on the tick once per player and stored
/// (`settle_pin_duration`; `mpv_ipc::duration`); the engine's COM getter is in-process.
pub(super) fn pin_duration(transport: &PinTransport) -> Option<f64> {
    transport.duration.or_else(|| {
        (current_media_type() == Some(MediaType::NativeVideo))
            .then(video_player::duration)
            .flatten()
    })
}

/// Ask the player on screen how long its film is, once per player, where this app has no length
/// for it at all (`mpv_ipc::duration`, mpv route only): the one fact only the player knows.
///
/// CONTRACT: runs only for `MediaType::Video` + `VideoRoute::Mpv` + `transport.duration.is_none()`
/// and live `VIDEO_PID`; latches `DURATION_ASKED = pid` BEFORE asking, so an unanswered ask leaves
/// the bar with no total rather than asking every tick. A relaunch changes the pid and is asked
/// again; a probe length or non-mpv route skips the ask. On an answer: fills `transport.duration`
/// if still `None` and `video_hw::note_the_loop_length(pid, duration)`. Tick only
/// (`src/ui/preview_window/event_loop.rs`), never paint.
pub(super) fn settle_pin_duration() {
    if current_media_type() != Some(MediaType::Video) {
        return;
    }

    let Some((path, _, transport, _)) = pinned_playback_state() else {
        return;
    };
    if transport.duration.is_some() || video_route(&path) != VideoRoute::Mpv {
        return;
    }

    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid == 0 || DURATION_ASKED.load(Ordering::SeqCst) == pid {
        return;
    }

    DURATION_ASKED.store(pid, Ordering::SeqCst);

    if let Some(duration) = mpv_duration(pid) {
        update_pin_transport(|transport| {
            if transport.duration.is_none() {
                transport.duration = Some(duration);
            }
        });
        // ORDER: arm the loop's own length record with the same pid-guarded number
        // (`video_hw::note_the_loop_length`): without a length `rewind_due` never wraps and
        // `video_retire.rs::pass_ended` never ends the pass.
        video_hw::note_the_loop_length(pid, duration);
    }
}

/// Duration in seconds of the mpv behind `pid`, asked over its IPC pipe (`mpv_ipc::duration`);
/// `None` for `pid == 0`, a pid with no held pipe (`mpv_ipc::answers_properties`; FFmpeg's player
/// has none), or an unanswered/unparseable reply. Sole caller `settle_pin_duration`.
fn mpv_duration(pid: u32) -> Option<f64> {
    if pid == 0 || !mpv_ipc::answers_properties(pid) {
        return None;
    }

    mpv_ipc::duration(pid)
}

/// Last pid whose mpv duration was asked for (`0` = none); `settle_pin_duration`'s one-ask latch
/// (a relaunch's new pid is asked once).
static DURATION_ASKED: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);

/// Whether a pinned preview is playing.
/// ORDER: `transport.paused_at.is_some()` -> `false`; else by `current_media_type()`:
/// - `NativeVideo`: `video_player::is_playing()` (engine session exists and is not failed);
/// - `Video`: `transport_playing(transport, VIDEO_PID.load(Acquire) != 0)` — app claims (`started`
///   set, `paused_at` clear) plus the published pid, because mpv/ffplay report nothing
///   (`transport_playing`);
/// - any `MediaType::is_animation()` kind: `!the_picture_is_paused()` — the app's own frame loop,
///   held only by the bar's Play button (a track-scrub hold, `PICTURE_HELD_ON_ITS_FRAME`, is a
///   gesture and deliberately not a pause);
/// - other kinds: `false`.
///
/// WHY `VIDEO_PID` (atomic) and not `is_video_process_running`: the latter is a reaping mutation
/// (locks `CURRENT_MEDIA`, `try_wait`s the child, clears `video_process`/`VIDEO_PID`/`VIDEO_HWND`,
/// player image and engine record, refreshes `A_PLAYER_MAY_BE_RUNNING`), not a paint/menu
/// predicate. The atomic pid is weaker — cleared only on confirmed death, so it can outlive the
/// process by a check (`pin_lifecycle.rs::pin_media_is_alive` does the confirmed-death read after
/// dropping the media lock) — and stronger: the pid read itself needs no lock.
pub(super) fn pin_is_playing(transport: &PinTransport) -> bool {
    if transport.paused_at.is_some() {
        return false;
    }

    match current_media_type() {
        Some(MediaType::NativeVideo) => video_player::is_playing(),
        Some(MediaType::Video) => {
            transport_playing(transport, VIDEO_PID.load(Ordering::Acquire) != 0)
        }
        // `is_animation()`: this app's own frame loop, not a player; `!the_picture_is_paused()`
        // is the bar's Play hold (`MediaData::paused`). A track-scrub hold
        // (`hold_the_picture_on_its_frame`) freezes the tick's advance but is a gesture, not a
        // pause, so the button's mark (what a press would do) stays as if playing.
        kind if kind.is_some_and(|kind| kind.is_animation()) => !the_picture_is_paused(),
        _ => false,
    }
}

/// Whether a sound is playing now: `CURRENT_MEDIA.video_process.is_some()` (ffplay route) or
/// `video_player::is_playing() && !video_player::is_paused()` (engine route). Callers:
/// `pin_menu.rs::menu_rows` (sound card Play/Pause row label),
/// `pin_bubble.rs::pin_media_is_playing` (bubble mark), `event_loop.rs` hover `sound_playing`
/// (beat/marquee cadence).
///
/// WHY the media for the ffplay route and not `VIDEO_PID`: a held player was killed without a wait
/// (`kill_player_process` sets `video_process = None`), while its pid stays published until death
/// is confirmed and would read as playing. Engine route asks `is_playing && !is_paused` because
/// `is_playing` alone is true for a held engine session (`audio_engine.rs::a_sound_that_is_held`).
///
/// ORDER: locks `CURRENT_MEDIA`, so callers must not hold it: `pin_bubble.rs::bubble_art` asks
/// `bubble_is_playing` before taking its media guard, and `pin_menu.rs::menu_rows` runs under
/// `PIN_STATE` only (pin -> media order).
pub(super) fn a_sound_is_playing() -> bool {
    let running = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.video_process.is_some()))
        .unwrap_or(false);

    running || (video_player::is_playing() && !video_player::is_paused())
}

/// Snapshot of the standing pin for transport actions: `(path, content, transport, volume)`; `None`
/// with no pin or a poisoned `PIN_STATE` lock.
pub(super) fn pinned_playback_state() -> Option<(PathBuf, ScreenRegion, PinTransport, PinVolume)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some((pin.path.clone(), pin.content, pin.transport, pin.volume))
}

/// `MediaData::paused` of the current media: true only while the bar's Play button holds an
/// animated picture (`hold_the_picture_itself`); `false` with no media or a poisoned
/// `CURRENT_MEDIA` lock.
///
/// ORDER: locks `CURRENT_MEDIA`; called from `pin_is_playing` (animation arm) and
/// `toggle_the_picture_playback`, including under a held `PIN_STATE` guard
/// (`pin_chrome_layout.rs::pin_is_playing_current`, pin -> media order).
pub(super) fn the_picture_is_paused() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.paused))
        .unwrap_or(false)
}

/// Hold (`true`) or release (`false`) the app-owned picture pause (`MediaData::paused`); the bar's
/// Play button on a played picture reaches this through `toggle_the_picture_playback`.
///
/// A picture has no player to tell, so `advance_frame` returns before moving `current_frame` while
/// `paused` (it still calls `sync_shared_frames`). Releasing sets
/// `last_frame_time = Instant::now()` so the held stretch is not caught up as a burst of frames.
/// No-op with no current media or a poisoned `CURRENT_MEDIA` lock.
pub(super) fn hold_the_picture_itself(paused: bool) {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return;
    };
    let Some(media) = media.as_mut() else {
        return;
    };

    media.paused = paused;
    if !paused {
        media.last_frame_time = Instant::now();
    }
}

/// Toggle the app-owned hold on a played picture:
/// `hold_the_picture_itself(!the_picture_is_paused())`. Sole caller `pin_input.rs` (Play release
/// on a bar whose `PinnedPreview::transport_controllable` is set — `is_played_picture`:
/// `AnimatedGif` / `AnimatedApng` / `AnimatedWebP`).
pub(super) fn toggle_the_picture_playback() {
    hold_the_picture_itself(!the_picture_is_paused());
}

/// Test-only count of `relaunch_pinned_player` calls (all relaunch routes), bumped under
/// `#[cfg(test)]`.
/// WHY: a re-entrant request that relaunches twice leaves the same observable state as one; the
/// counter tells them apart (`restart_count`, reset by `clear_restart_count`).
#[cfg(test)]
pub(super) static RESTART_COUNT: AtomicU64 = AtomicU64::new(0);

/// Test-only: current `RESTART_COUNT` (Acquire).
#[cfg(test)]
pub(super) fn restart_count() -> u64 {
    RESTART_COUNT.load(Ordering::Acquire)
}

/// Test-only: reset `RESTART_COUNT` and `LAST_RESTART_REASON` to 0 (SeqCst) so each test starts
/// clean.
#[cfg(test)]
pub(super) fn clear_restart_count() {
    RESTART_COUNT.store(0, Ordering::SeqCst);
    LAST_RESTART_REASON.store(0, Ordering::SeqCst);
}

/// Numeric code (`RestartReason::code`) of the last `relaunch_pinned_player` reason; `0` = none.
/// Written before the spawn; the trace line names the same reason as a word (`as_str`).
/// Read by tests (`last_restart_reason`) and consumed once by
/// `pin_film_thumbnail.rs::hand_the_picture_over` (`take_the_last_restart_reason`) to decide
/// whether a seek began the source and `note_the_seek_picture` should write the seek picture line.
pub(super) static LAST_RESTART_REASON: AtomicU64 = AtomicU64::new(0);

/// Test-only decode of `LAST_RESTART_REASON` without clearing it (`take_the_last_restart_reason`
/// consumes).
#[cfg(test)]
pub(super) fn last_restart_reason() -> Option<RestartReason> {
    RestartReason::of_code(LAST_RESTART_REASON.load(Ordering::Acquire))
}

/// Take (swap to 0, AcqRel) and decode `LAST_RESTART_REASON`; `None` when none was recorded.
/// Sole production caller `pin_film_thumbnail.rs::hand_the_picture_over`: decides once whether a
/// seek began the source it is about to draw, so one reason is never read as a second seek's.
pub(super) fn take_the_last_restart_reason() -> Option<RestartReason> {
    RestartReason::of_code(LAST_RESTART_REASON.swap(0, Ordering::AcqRel))
}

/// Why a player is begun again; every `relaunch_pinned_player`/`restart_pinned_player` call names
/// one (stored in `LAST_RESTART_REASON`, traced as `as_str`).
///
/// Producers:
/// - `Seek`: ffplay seek relaunch (`seek_pinned_playback`);
/// - `Subtitle`: non-mpv subtitle step (`step_pinned_subtitle`);
/// - `End`: pass-end rewind/restart of a gone or finished non-mpv player
///   (`video_retire.rs::loop_ended_pinned_player`, `video_hw.rs::video_loop_tick`,
///   `toggle_pinned_playback`);
/// - `Engine`: hover->pin handover (`begin_the_pinned_film_at_the_hovers_frame`), adopted film
///   begins (`begin_the_adopted_film_in_the_host`), and hold/release key-pipe refusal fallback
///   (`toggle_pinned_playback`);
/// - `Sound`: silent-film ladder's last rung (`audio_guard` ->
///   `begin_the_pinned_film_again_for_its_sound`);
/// - `Volume`: encoded and round-tripped but no production producer: volume is settled in place
///   (`pin_chrome_layout.rs::settle_pin_volume`).
///
/// No gesture or resize reason exists: pin-window press/drag/resize leave the running player alone
/// (`pin_drag.rs::begin_pin_drag`; `pin_install.rs::relayout_pinned_media` Video arm -> `None`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum RestartReason {
    Seek,
    Volume,
    Subtitle,
    End,
    Engine,
    /// A player begun again because the film it was playing had no sound at all: `audio_guard`'s
    /// `Step::BeginAgain` rung after the in-place rungs failed
    /// (`begin_the_pinned_film_again_for_its_sound`).
    Sound,
}

impl RestartReason {
    /// Lowercase word in the `player restarted for ...` trace line and in tests (see
    /// `RestartReason`).
    pub(super) fn as_str(self) -> &'static str {
        match self {
            RestartReason::Seek => "seek",
            RestartReason::Volume => "volume",
            RestartReason::Subtitle => "subtitle",
            RestartReason::End => "end",
            RestartReason::Engine => "engine",
            RestartReason::Sound => "sound",
        }
    }

    /// Numeric code stored in `LAST_RESTART_REASON` (`of_code` is the inverse; `0` = none).
    fn code(self) -> u64 {
        match self {
            RestartReason::Seek => 1,
            RestartReason::Volume => 2,
            RestartReason::Subtitle => 3,
            RestartReason::End => 4,
            RestartReason::Engine => 5,
            RestartReason::Sound => 6,
        }
    }

    fn of_code(code: u64) -> Option<RestartReason> {
        match code {
            1 => Some(RestartReason::Seek),
            2 => Some(RestartReason::Volume),
            3 => Some(RestartReason::Subtitle),
            4 => Some(RestartReason::End),
            5 => Some(RestartReason::Engine),
            6 => Some(RestartReason::Sound),
            _ => None,
        }
    }
}

/// Relaunch the pinned player at `seconds` without a hover handover
/// (`relaunch_pinned_player(.., handover = false, reason, kind = None)`).
///
/// Callers and `holding` (new player starts held; `transport.begun(seconds, pid != 0, holding)`):
/// - `Seek`: ffplay seek relaunch (`seek_pinned_playback`, `holding = pinned_is_held()`);
/// - `Subtitle`: non-mpv subtitle step (`step_pinned_subtitle`, `holding = paused_at.is_some()`);
/// - `End`: pass-end rewind (`video_retire.rs::loop_ended_pinned_player`: `true` on the
///   Pause-at-top relaunch, `false` on the gone-player rewind; `video_hw.rs::video_loop_tick` and
///   `toggle_pinned_playback` finished-restart: `false`);
/// - `Engine`: refusal fallback (`toggle_pinned_playback` release: `false`), adopted film Model arm
///   (`false`) and ffplay arm (`holding = paused_at.is_some()`) in
///   `begin_the_adopted_film_in_the_host`;
/// - `Sound`: `begin_the_pinned_film_again_for_its_sound` (`holding = paused_at.is_some()`).
///
/// CONTRACT: the new player is given `pinned_volume_level()` (the pin's own level; tray setting
/// only with no pin) and `pinned_subtitle()`, and `with_pin` records `volume.playing_at = volume`.
/// Same relaunch-at-a-second bargain as the sound path (`audio_engine.rs::start_audio_player`).
/// The wrapper does not kill the outgoing player: `relaunch_pinned_player` owns the cover/retire
/// order (`FreezeRoad::Dc` still, else retire once the replacement's window arrives) and
/// deliberately does not call `stop_video_playback` (which kills the player and clears its window
/// at once). `holding` is the caller's decision; the relaunch only writes it down
/// (`PinTransport::begun`).
pub(super) fn restart_pinned_player(
    path: &PathBuf,
    content: ScreenRegion,
    seconds: f64,
    holding: bool,
    reason: RestartReason,
) {
    relaunch_pinned_player(path, content, seconds, holding, false, reason, None);
}

/// Relaunch the pin's film because it has no sound at all: `audio_guard`'s last rung
/// (`Step::BeginAgain`; caller `event_loop.rs` after `audio_guard::tick`).
///
/// Calls `restart_pinned_player` with `&showing`, `content`, `pinned_playhead().unwrap_or(0.0)`,
/// `transport.paused_at.is_some()` and `RestartReason::Sound` — a non-handover relaunch, so the
/// `relaunch_pinned_player` cover/retire order keeps the picture on screen. No player property is
/// written; the hold state rides `transport.begun(seconds, pid != 0, paused_at.is_some())`, so a
/// held film is re-held through `pending_hold`/`settle_pending_hold` and a playing one plays on.
///
/// CONTRACT: `false` without relaunching when there is no pin/transport (or poisoned `PIN_STATE`),
/// the pin has moved to another film (`showing != path`), or a hover handover is pending for
/// `VIDEO_PID` (`pin_film_thumbnail::a_handover_is_pending_for`). Otherwise `true` after calling
/// `restart_pinned_player` (even if the spawn fails, `pid == 0`); caller ignores the bool.
pub(super) fn begin_the_pinned_film_again_for_its_sound(path: &Path) -> bool {
    let Some((showing, content, transport, _)) = pinned_playback_state() else {
        return false;
    };
    // GOTCHA: the guard was armed for `path`; the pin now shows another film, so the player up
    // belongs to it and must not be replaced for this file's silence.
    if showing != path {
        return false;
    }
    // A picture changing hands is the pin's own business; restarting under a pending handover
    // would replace the source the host is about to be handed
    // (`pin_film_thumbnail::a_handover_is_pending_for`).
    if pin_film_thumbnail::a_handover_is_pending_for(VIDEO_PID.load(Ordering::Acquire)) {
        return false;
    }

    restart_pinned_player(
        &showing,
        content,
        pinned_playhead().unwrap_or(0.0),
        transport.paused_at.is_some(),
        RestartReason::Sound,
    );
    true
}

/// Take the hovered film's player over as the pin's player: relaunch with `handover = true`
/// (`RestartReason::Engine`).
///
/// The outgoing hover player is frozen in place (`freeze_the_outgoing_picture`) instead of being
/// covered/ended; `seconds` becomes the player's own `time-pos` when it answers
/// (`freeze_the_hover`), else the caller's estimate; the new player is launched held on that second
/// (`hold` -> `video_launch::mpv_args` `--start`/`--pause`).
/// `hold_the_hover_for_the_handover` keeps the hover as the picture until
/// `pin_film_host::settle_pin_handover` retires it, or `retire_orphaned_player` ends it at once
/// when the spawn failed (`pid == 0`).
pub(super) fn begin_the_pinned_film_at_the_hovers_frame(
    path: &PathBuf,
    content: ScreenRegion,
    seconds: f64,
    holding: bool,
) {
    relaunch_pinned_player(
        path,
        content,
        seconds,
        holding,
        true,
        RestartReason::Engine,
        None,
    );
}

/// The relaunch `restart_pinned_player` and `begin_the_pinned_film_at_the_hovers_frame` share;
/// `handover` marks a hover take-up (`begin_the_pinned_film_at_the_hovers_frame`).
///
/// CONTRACT: `kind` is the launching file's media kind where the caller knows it, forwarded to
/// `start_video_playback`. Every video relaunch passes `None` (the host question then resolves
/// `current_media_type`; only the model branch needs a literal kind, see the GOTCHA on
/// `video_playback.rs::start_video_playback_where`). The Model arm of
/// `begin_the_adopted_film_in_the_host` is the one caller that passes `Some(MediaType::Model)`:
/// `restart_pinned_player` would hand `None` to `start_video_playback` and the model would fall
/// into the mpv/ffplay road instead of `f3d_player::launch`.
fn relaunch_pinned_player(
    path: &PathBuf,
    content: ScreenRegion,
    seconds: f64,
    holding: bool,
    handover: bool,
    reason: RestartReason,
    kind: Option<MediaType>,
) {
    #[cfg(test)]
    {
        RESTART_COUNT.fetch_add(1, Ordering::AcqRel);
    }
    LAST_RESTART_REASON.store(reason.code(), Ordering::SeqCst);
    // Trace/handover contract: every relaunch names its `RestartReason` in the trace line
    // (`player restarted for ...`) and in `LAST_RESTART_REASON` (stored above); a pid that changes
    // with no reason is a bug. The words are exactly the producers listed on `RestartReason`.

    let width = (content.2 - content.0).max(1);
    let height = (content.3 - content.1).max(1);
    let volume = pinned_volume_level();
    let subtitle = pinned_subtitle();

    // ORDER: read `VIDEO_PID` (the published record) before spawning, and not the handle in
    // `CURRENT_MEDIA`: starting the replacement overwrites the record, and a deliberately retired
    // player does not clear it (only a confirmed death does), so it still names the process that
    // was there a moment ago. It is also the only account of a player whose handle was dropped
    // without a kill being confirmed — the process `kill_stray_video_process` exists to sweep.
    let replaced = VIDEO_PID.load(Ordering::SeqCst);

    // ORDER: the picture on screen is covered before anything is begun over it, by the run's road
    // (`FreezeRoad`). `Dc` captures the source window's own DC at this release (~1 ms `BitBlt`)
    // into the host's retained cover, flushes, releases the registration and ends the player at
    // once, freeing its file/sound/GPU devices before the replacement. A rejected/dark frame
    // returns false with nothing painted, unregistered or ended (the `off` road for that relaunch;
    // `pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`).
    //
    // A hover take-up is not this road: the hover's player is the frame the pin's player is begun
    // on and must live until it is read (`begin_the_pinned_film_at_the_hovers_frame`).
    let still_stands = match (freeze_road(), handover) {
        (FreezeRoad::Dc, false) => {
            pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc(replaced, seconds)
        }
        // GOTCHA: a hover is held whatever `FreezeRoad` says — its player is the frame the pin's
        // player is begun on and is read back before it is let go of, so it is never replaced by a
        // still of this app's (`begin_the_pinned_film_at_the_hovers_frame`).
        (_, true) => {
            freeze_the_outgoing_picture(replaced);
            false
        }
        (FreezeRoad::Off, false) => false,
    };
    if still_stands {
        // ORDER: the player the still was taken of is ended before its replacement is begun; the
        // still keeps the band from the host's black, and nothing of the player is on screen any
        // more, so `retire_orphaned_player`'s no-wait kill has nothing left to protect
        // (`video_retire.rs::retire_orphaned_player`).
        retire_orphaned_player(replaced);
        if replaced != 0 {
            note_pin_trace!("outgoing player ended at once pid {replaced}");
        }
    }

    // ORDER: a relaunch is a new generation — bump `PIN_PLAYER_GENERATION`, then reap the
    // superseded in-flight relaunch BEFORE spawning this replacement. Spawn-then-kill leaves a
    // window in which the stale player can publish: its window arrives, the monitor finds it, and
    // it is shown at a stale box beside its replacement. Killed first, it is dying before its
    // replacement exists. Only a confirmed kill clears the record; an unconfirmed kill stays
    // pending for the next relaunch to retry (`reap_superseded_relaunch`).
    PIN_PLAYER_GENERATION.fetch_add(1, Ordering::AcqRel);
    let killed = reap_superseded_relaunch();

    // The handle is taken out of the media (background work cancelled) without killing the
    // process here: it was already ended above on the `Dc` road, or is ended below once the
    // replacement's window arrives (`retire_replaced_player`), held for the handover
    // (`hold_the_hover_for_the_handover`), or swept on a failed spawn (`kill_stray_video_process`).
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.cancel_background_work();
            media.video_process = None;
        }
    }

    // ORDER: read a hover's second off the player (`freeze_the_hover`) after the freeze above and
    // before `forget_pipe` below: mpv's `time-pos` names the frame the user is looking at, while
    // the app clock is only an estimate — good enough to begin on, not to stand a handover on
    // (`pin_film_host::the_hosted_frame_is_presented`). An unanswered read leaves the estimate
    // (`seconds` argument) as the start second.
    let frozen = if handover {
        freeze_the_hover(replaced)
    } else {
        None
    };
    let seconds = frozen.unwrap_or(seconds);

    // ORDER: forget the replaced player's IPC slot before spawning (`mpv_ipc::forget_pipe`): the
    // slot is single, pipe names are per-launch unique (`mpv_ipc::next_pipe_name`), and the
    // replacement's `remember_pipe` takes the slot, so late writes for `replaced` fail closed.
    // After the `time-pos` read above the frozen hover has only its kill left
    // (`pin_film_host::retire_the_frozen_hover`).
    mpv_ipc::forget_pipe(replaced);

    let process = start_video_playback(
        path, content.0, content.1, width, height, seconds, handover, volume, subtitle, kind,
    );
    let pid = process.as_ref().map(|player| player.id()).unwrap_or(0);
    note_pin_trace!(
        "player restarted for {} from {replaced} to {pid}",
        reason.as_str()
    );

    // A preloaded subtitle copy rides this relaunch: the launch names the film's copy from cached
    // geometry in its filter chain (`video_launch::subtitle_filter`), and this call clears and
    // traces the marker (`preload_the_subtitles_for_the_next_relaunch`).
    if take_the_pending_subtitles(path) {
        note_pin_trace!(
            "subtitle carried into a relaunch pid {pid} file {}",
            path_name(path)
        );
    }

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.video_process = process;
        }
    }

    // ORDER: the outgoing player is retired only after the replacement was spawned and installed
    // above: `retire_replaced_player(replaced, pid)` parks it for the loop to end once the new
    // player's window arrives, so a picture stays on screen through the open wait. Skipped when
    // `killed == Some(replaced)` (just reaped), on the `Dc` cover (`still_stands`: already ended),
    // or on handover (the hover is held instead; next branch).
    if pid != 0 {
        // The superseded player just reaped was also `VIDEO_PID`: it never showed, so there is
        // nothing to park and nothing will ever show it.
        if killed != Some(replaced) {
            if handover {
                // Hover take-up: the hover stays the picture until the pin has drawn the same
                // frame. `pin_film_host::settle_pin_handover` retires it on every terminal path;
                // ending it here would leave the band the desktop for the player's open+decode
                // time, the flash this wait exists to keep out.
                pin_film_host::hold_the_hover_for_the_handover(replaced, seconds);
            } else if !still_stands {
                retire_replaced_player(replaced, pid);
            }
        }
    } else if handover {
        // Handover with no replacement (`pid == 0`): no swap will happen, so the frozen hover is
        // ended now through `retire_orphaned_player` (kill request; an unconfirmed kill is parked
        // in `ORPHANED_VIDEO_KILLS` for the loop's retry) instead of waiting for a handover that
        // never comes.
        retire_orphaned_player(replaced);
    } else {
        // No replacement (`pid == 0`), not a handover: nothing will arrive, so end the standing
        // player now with `kill_stray_video_process` (kills the live `VIDEO_PID`, or clears state
        // when already dead).
        kill_stray_video_process();
    }

    // The tick re-asserts a player's window every 200 ms (`PIN_TOPMOST_REASSERT_MS`), but a
    // relaunch is one window gone and another arriving, so place/show it now via
    // `show_current_replacement`. On a film drawn in the pin's host this is a place, not a show:
    // the host is already up and the standing registration is the picture, so a window that has
    // decoded nothing is never put in front of one that is still drawing
    // (`show_current_replacement`).
    //
    // GOTCHA: generation gate and show are not atomic (`pending_relaunch_is_current` then
    // `ensure_video_window_topmost`). `note_pinned_relaunch` tags the player with the generation
    // current here; a newer relaunch's bump+reap kills this in-flight player, and a bump landing
    // between tag and show is caught immediately after by `revalidate_shown_replacement`, which
    // hides the condemned window (only while `VIDEO_PID == pid`) and retries the reap
    // (`show_current_replacement`).
    note_pinned_relaunch(pid);
    show_current_replacement(pid, content);

    update_pin_transport(|transport| transport.begun(seconds, pid != 0, holding));
    with_pin(|pin| pin.volume.playing_at = volume);
}

/// Read the frozen hover player's own position in seconds:
/// `mpv_ipc::get_property(pid, "time-pos")`; `None` when the pipe does not answer or the reply
/// does not parse.
///
/// The freeze itself already happened (`freeze_the_outgoing_picture`): mpv holds its last frame
/// when paused and the hover window goes on showing it, so nothing is captured, painted over or
/// hidden during the take-up (`begin_the_pinned_film_at_the_hovers_frame`). `None` keeps the
/// caller's estimate (`seconds` from `pin_playhead`) as the start second.
fn freeze_the_hover(pid: u32) -> Option<f64> {
    mpv_ipc::get_property(pid, "time-pos").and_then(|answer| answer.parse().ok())
}

/// Hold the player being replaced in place for a hover take-up — no capture, scaling, painting or
/// hide. mpv: `set_property pause true` down its pipe (`mpv_ipc::set_paused`), keeping its last
/// frame. FFmpeg's player has no command channel: it is suspended where it stands
/// (`ffplay_window::suspend_player_threads`), and `pin_film_thumbnail::the_sources_picture_is_lit`
/// samples the host source's client on the spot so the trace says whether the picture DWM keeps
/// drawing is really there (`ok`/`black`/`none`).
///
/// CONTRACT: `true` iff mpv's pipe write landed or at least one FFmpeg thread was suspended;
/// `false` for `pid == 0` or a player with nothing to hold (the wait stays the old walk-and-jump).
/// Sole production caller: `relaunch_pinned_player` `handover` arm (`Dc`/`Off` pin relaunches
/// cover or walk instead, `FreezeRoad`). The held player is never resumed: it is killed when the
/// handover ends (`pin_film_host::settle_pin_handover` -> `retire_the_frozen_hover`).
pub(super) fn freeze_the_outgoing_picture(pid: u32) -> bool {
    if pid == 0 {
        return false;
    }

    if mpv_ipc::set_paused(pid, true) {
        note_pin_trace!("outgoing picture frozen pid {pid} by the pipe");
        return true;
    }

    // FFmpeg route: no command channel, so suspend its threads where they stand; the frame it
    // last presented stays up. Sample the host source's client so the trace records whether that
    // picture is actually lit.
    let threads = suspend_player_threads(pid);
    if threads == 0 {
        return false;
    }

    let sample = match pin_film_thumbnail::the_sources_picture_is_lit(pid) {
        Some(true) => "ok",
        Some(false) => "black",
        None => "none",
    };
    note_pin_trace!(
        "outgoing picture frozen pid {pid} suspended threads {threads} sample {sample}"
    );
    true
}

/// How a relaunch covers its outgoing player: from `RHP_FREEZE`, read once per run
/// (`freeze_road_from`, `FREEZE_ROAD`).
///
/// - `Dc` (default; unset, `dc`, or any unknown value): one `BitBlt` (~1 ms) captures the source
///   window's own DC at the release into the host's retained cover, flushes (`DwmFlush`), releases
///   the registration and ends the outgoing player, in that order
///   (`pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc`). A frame whose sampled grid is
///   under the lit threshold is never painted: that relaunch behaves as `Off` (nothing painted,
///   unregistered or ended), so this road can lose a cover but cannot paint a black band.
/// - `Off`: no cover; the registration goes on drawing the old player, which keeps playing until
///   the replacement's source takes over (`pin_film_thumbnail::hand_the_picture_over`). Also the
///   one-relaunch fallback for a rejected `Dc` capture.
///
/// Old roads (`capture`, `still`, `suspend`, `key`, `hide`) are deleted; `ARCHITECTURE.md`'s seek
/// road table keeps why each failed so none is rebuilt.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum FreezeRoad {
    Off,
    Dc,
}

/// `RHP_FREEZE` as a cover road: `off` (trimmed) is the only named arm; anything else — unset,
/// `dc`, unknown, other case — is `Dc` (`FreezeRoad`), because a value the build cannot read must
/// not silently turn the cover off.
pub(super) fn freeze_road_from(setting: Option<&str>) -> FreezeRoad {
    match setting.map(str::trim) {
        Some("off") => FreezeRoad::Off,
        _ => FreezeRoad::Dc,
    }
}

/// This run's freeze road, read once from `RHP_FREEZE` on first use; every relaunch of the run
/// agrees on it (`FreezeRoad`).
static FREEZE_ROAD: Lazy<FreezeRoad> =
    Lazy::new(|| freeze_road_from(std::env::var("RHP_FREEZE").ok().as_deref()));

/// This relaunch's freeze road: the test override when set (`stand_the_freeze_road_in`), else the
/// run's `FREEZE_ROAD`.
pub(super) fn freeze_road() -> FreezeRoad {
    #[cfg(test)]
    if let Some(road) = FREEZE_ROAD_STAND_IN.lock().ok().and_then(|held| *held) {
        return road;
    }
    *FREEZE_ROAD
}

/// Test-only override slot read by `freeze_road` in place of the run's `FREEZE_ROAD`, letting one
/// test choose a road the process-wide `RHP_FREEZE` cannot change per test.
#[cfg(test)]
static FREEZE_ROAD_STAND_IN: Mutex<Option<FreezeRoad>> = Mutex::new(None);

/// Set (`Some`) or clear (`None`) the test freeze-road override read by `freeze_road`; a poisoned
/// lock is a no-op. Tests restore `None` so the slot does not leak into the next test.
#[cfg(test)]
pub(super) fn stand_the_freeze_road_in(road: Option<FreezeRoad>) {
    if let Ok(mut held) = FREEZE_ROAD_STAND_IN.lock() {
        *held = road;
    }
}

/// Whether the standing pin's transport is held or has lost its player:
/// `pin.transport.paused_at.is_some()` (`PinTransport::held`, `begun(from, up, true)` and
/// `player_gone` set it; `sought` moves it); `false` with no pin or poisoned `PIN_STATE` lock.
///
/// Callers: `seek_pinned_playback` (the non-mpv `Video` relaunch's `holding` argument; no
/// transport in hand) and `pin_film_host.rs::settle_pin_handover` (skips the `--pause` release
/// when the pin is already user-held).
pub(super) fn pinned_is_held() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.transport.paused_at.is_some()))
        .unwrap_or(false)
}

/// Subtitle track the standing pin remembers (`PinTransport::subtitle`): subtitle-relative
/// index `0..streams` chosen at take-up (`video_subtitles(path).chosen()`) and written by
/// `step_pinned_subtitle` on the non-mpv route (mpv steps via `cycle_subtitles`, no app index);
/// `None` with no pin or no track chosen/probed.
/// Caller: `relaunch_pinned_player` passes it to `start_video_playback`.
pub(super) fn pinned_subtitle() -> Option<usize> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    pin.transport.subtitle
}

/// Take a pinned video to `seconds` of its file (`UNIT: seconds`).
///
/// CONTRACT (by route; sole production caller `pin_input.rs::pinned_transport_release` on bar
/// release — a drag paints `transport.seeking` as the playhead and does not seek while moving):
/// - `NativeVideo`: `video_player::seek(seconds)` in place, then `PinTransport::sought(seconds)`.
/// - `Video`, `VideoRoute::Mpv`: `mpv_ipc::seek_absolute(pid, seconds)` in place. On pipe-write
///   success: `PinTransport::sought(seconds)` plus `started = (now, seconds)`, and
///   `video_hw::rebase_video_loop_clock_to`. Pipe-write failure: `restart_pinned_player`.
/// - `Video`, non-mpv (`Ffplay`): `restart_pinned_player(.., RestartReason::Seek)` — the player
///   is ended and begun again at `seconds`.
/// - Any other media kind: no-op.
///
/// WHY Ffplay relaunches instead of using ffplay's seek keys: those keys are fixed steps (10 s
/// left/right, 60 s up/down — `src/shell/key_input.rs`), not "go to this second". `-ss` names the
/// second at spawn and sits after the input so the `subtitles` filter draws
/// (`video_playback.rs::start_video_playback_where`). `relaunch_pinned_player` reads
/// `pinned_subtitle()` into the launch filter chain (`video_launch::subtitle_filter`), keeping an
/// offset subtitle track aligned with the sought picture.
pub(super) fn seek_pinned_playback(path: &PathBuf, content: ScreenRegion, seconds: f64) {
    match current_media_type() {
        Some(MediaType::NativeVideo) => {
            video_player::seek(seconds);

            // Paused file: `pin_playhead` answers `paused_at` before the engine clock, so the
            // held second must move with the seek or the bar snaps back to where the pause began.
            update_pin_transport(|transport| transport.sought(seconds));
        }
        // A held file stays held: mpv's `sought` moves `paused_at`; the FFmpeg relaunch passes
        // `holding = pinned_is_held()` to `PinTransport::begun`, which sets `paused_at` and
        // `pending_hold` (delivered once a window exists, `video_retire.rs::settle_pending_hold`).
        Some(MediaType::Video) => {
            if video_route(path) == VideoRoute::Mpv
                && mpv_ipc::seek_absolute(VIDEO_PID.load(Ordering::SeqCst), seconds)
            {
                // mpv seeks in place: the player stays; `started` is rebased onto the sought
                // second (`sought` moves `paused_at` and keeps the hold: mpv's `seek` leaves
                // `pause` set). Only a successful pipe write reaches here; a failed write falls
                // to the relaunch below rather than claiming a second mpv never went to.
                update_pin_transport(|transport| {
                    transport.sought(seconds);
                    transport.started = Some((Instant::now(), seconds));
                });
                // Loop-pass clock too: an in-place seek leaves the player running on its old
                // clock, so without this a seek near the film's end reads as a finished pass on
                // the next tick and wraps to zero (`video_hw::rebase_video_loop_clock_to`).
                video_hw::rebase_video_loop_clock_to(VIDEO_PID.load(Ordering::SeqCst), seconds);
                // One bounded trace read per seek: source client vs placed client vs player's
                // reported picture size (`pin_film_thumbnail::note_the_seek_picture`).
                pin_film_thumbnail::note_the_seek_picture(
                    VIDEO_PID.load(Ordering::SeqCst),
                    seconds,
                );
            } else {
                // Non-mpv route or failed pipe write: relaunch with `RestartReason::Seek`. On
                // `FreezeRoad::Dc` a lit outgoing frame is captured as the host cover and the old
                // player is ended at once; otherwise (capture rejected, `Off`, no host) the old
                // player keeps drawing until the replacement takes the picture over
                // (`relaunch_pinned_player`).
                restart_pinned_player(
                    path,
                    content,
                    seconds,
                    pinned_is_held(),
                    RestartReason::Seek,
                );
            }
        }
        _ => {}
    }
}

/// Hold a pinned video where it is or set it going again: the transport bar's Play button and the
/// Space/toggle target for `Video`/`NativeVideo` (`toggle_pinned_by_key` ->
/// `toggle_the_player_on_screen`; `pin_bubble.rs::{bubble_playback_to_park,
/// put_back_bubble_playback}` also call it to park/resume a film on collapse).
///
/// CONTRACT (with `playing = pin_is_playing(transport)`, `playhead = pin_playhead(transport)`):
/// - `NativeVideo`: `video_player::set_paused(playing)`; records `held(playhead)` when playing,
///   else `released(playhead)`.
/// - `Video`: `VideoRoute::Mpv` holds/releases over the pipe (`mpv_ipc::set_paused`); any other
///   route posts the ffplay pause key (`ffplay_window.rs::video_key_pause`, a toggle). Both keep
///   the player alive: a hold is not a relaunch. `video_key_pause` refuses while a held player's
///   level is owed to the next player
///   (`ffplay_window.rs::pinned_level_is_owed_to_the_next_player`); refused hold ->
///   `hold_pinned_player_without_a_key`; refused release -> relaunch at the held second with
///   `holding = false` (`RestartReason::Engine`) so the new player gets the pin's level.
/// - `transport.pending_hold`: a relaunch hold not yet delivered; the player is still playing, so
///   the press records `released(paused_at)` and no key is sent (`settle_pending_hold` delivers an
///   un-cancelled hold once the window exists).
/// - Not playing and not pending: `from = paused_at` (0.0 when `paused_at >= duration > 0`, a
///   finished film — mpv stays on its last frame via `--keep-open=yes`/`--keep-open-pause=no`,
///   ffplay may be held at EOF). Finished mpv is sought to 0.0 then un-paused; a held mpv is
///   un-paused at `from` (`set_paused(false)` also resumes a press-paused player; mpv's `seek`
///   keeps `pause`). Finished non-mpv restarts at 0.0 (`RestartReason::End`). Otherwise key/pipe
///   release -> `released(from)` + loop-clock rebase, falling back to a relaunch at `from` with
///   `holding = false` (`RestartReason::Engine`).
pub(super) fn toggle_pinned_playback(
    path: &PathBuf,
    content: ScreenRegion,
    transport: PinTransport,
) {
    let playing = pin_is_playing(&transport);
    let playhead = pin_playhead(&transport).unwrap_or(0.0);

    match current_media_type() {
        Some(MediaType::NativeVideo) => {
            video_player::set_paused(playing);
            update_pin_transport(|state| {
                if playing {
                    state.held(playhead);
                } else {
                    // The engine reports its own position; `paused_at` is only what the bar showed
                    // when the press landed. `released` rebases `started` (unread for NativeVideo)
                    // and clears `paused_at`/`pending_hold`/`seeking`.
                    state.released(playhead);
                }
            });
        }
        Some(MediaType::Video) => {
            // mpv: `set_property pause` over the pipe. ffplay: posted `P` key to its window
            // (`video_key_pause`). Neither relaunches; both return false when the player cannot
            // be told (no window/pipe, or level owed to the next player).
            let mpv = video_route(path) == VideoRoute::Mpv;
            let hold_the_player = |paused: bool| {
                if mpv {
                    mpv_ipc::set_paused(VIDEO_PID.load(Ordering::SeqCst), paused)
                } else {
                    video_key_pause()
                }
            };

            if transport.pending_hold {
                // Relaunch hold not delivered yet: the player is playing, so release the held
                // second without sending a key; `released` also clears `pending_hold`.
                update_pin_transport(|state| state.released(transport.paused_at.unwrap_or(0.0)));
            } else if playing {
                if hold_the_player(true) {
                    update_pin_transport(|state| state.held(playhead));
                } else {
                    hold_pinned_player_without_a_key(playhead);
                }
            } else {
                // `paused_at >= duration > 0` is a finished film (see `loop_ended_pinned_player`),
                // not a mid-file pause: the play press restarts from the top (`from = 0.0`).
                let held = transport.paused_at.unwrap_or(0.0);
                let finished = transport
                    .duration
                    .is_some_and(|duration| duration > 0.0 && held >= duration);
                let from = if finished { 0.0 } else { held };
                if finished && mpv {
                    // mpv stays on its last frame rather than pausing (`mpv_args`): seek to the
                    // top; the `set_paused(false)` below also resumes a press-paused player, since
                    // mpv's `seek` keeps `pause` set.
                    mpv_ipc::seek_absolute(VIDEO_PID.load(Ordering::SeqCst), from);
                }
                // Finished on a non-mpv route: relaunch at the top (`RestartReason::End`). Resuming
                // ffplay at EOF plays the tail out and lets its window close (band hole), and ffplay
                // keys cannot jump to zero (`video_launch::rewind_launch_seconds`).
                if finished && !mpv {
                    restart_pinned_player(path, content, from, false, RestartReason::End);
                } else if hold_the_player(false) {
                    update_pin_transport(|state| state.released(from));
                    // Loop-pass clock too: it kept counting through the hold, so left alone the
                    // resumed pass reads as ending early and wraps
                    // (`video_hw::rebase_video_loop_clock_to`).
                    video_hw::rebase_video_loop_clock_to(VIDEO_PID.load(Ordering::SeqCst), from);
                } else {
                    // `holding = false`: the press is a release, so the relaunched player must
                    // play; `holding = true` would set `pending_hold` and re-hold it on window
                    // arrival.
                    restart_pinned_player(path, content, from, false, RestartReason::Engine);
                }
            }
        }
        _ => {}
    }
}

/// Hold a pinned film whose player cannot be given a key (no window yet/gone, or level owed) by
/// ending it: cancels media background work, `stop_video_playback` (kills the player, drops its
/// handle), then records `PinTransport::player_gone(playhead)`.
///
/// CONTRACT: unlike `PinTransport::held` (which keeps `started`), `player_gone` clears `started`
/// and sets `paused_at = Some(playhead)`: the bar stands at `playhead` and the next play press
/// relaunches from there. Callers: `toggle_pinned_playback` (refused hold) and
/// `video_retire.rs::loop_ended_pinned_player` (`Pause` end of file with no key window).
pub(super) fn hold_pinned_player_without_a_key(playhead: f64) {
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.cancel_background_work();
            stop_video_playback(media);
        }
    }
    update_pin_transport(|state| {
        state.player_gone(playhead);
    });
}

/// Step the pinned film to its next subtitle track.
///
/// CONTRACT: only `MediaType::Video` with a pinned playback state. `VideoRoute::Mpv` first tries
/// `mpv_ipc::cycle_subtitles` over the pipe and returns on success (`cycle sub`; mpv picked its own
/// tracks, no index is recorded). Otherwise `next_subtitle(transport.subtitle,
/// video_subtitles(&path).count)`; returns on `None` or when the next equals the current one
/// (single stream wrap). Writes `PinTransport::subtitle = Some(next)` before
/// `restart_pinned_player(.., pinned_playhead().unwrap_or(0.0), paused_at.is_some(),
/// RestartReason::Subtitle)` so a failed relaunch still keeps the requested track.
///
/// Refusals: zero streams from `video_subtitles` (unprobed, unmeasurable, or `Preview Settings →
/// Video → Subtitles` off) means no guessed track in `video_launch::subtitle_filter`; `NativeVideo`
/// is refused because `video_player` has no subtitle path.
///
/// Caller: `pin_geometry.rs::pin_command_request` (`PinCommand::NextSubtitle`, `T` key).
pub(super) fn step_pinned_subtitle() {
    if current_media_type() != Some(MediaType::Video) {
        return;
    }

    let Some((path, content, transport, _)) = pinned_playback_state() else {
        return;
    };

    // mpv picks and draws its own tracks: `cycle sub` over the pipe needs no app index and no
    // relaunch. A failed write (no pipe) falls through to the next-number + relaunch road below.
    if video_route(&path) == VideoRoute::Mpv
        && mpv_ipc::cycle_subtitles(VIDEO_PID.load(Ordering::SeqCst))
    {
        return;
    }

    let Some(next) = next_subtitle(transport.subtitle, video_subtitles(&path).count) else {
        return;
    };

    if Some(next) == transport.subtitle {
        return;
    }

    update_pin_transport(|state| state.subtitle = Some(next));
    restart_pinned_player(
        &path,
        content,
        pinned_playhead().unwrap_or(0.0),
        transport.paused_at.is_some(),
        RestartReason::Subtitle,
    );
}

/// Hand the pinned film's copied subtitle file to a running mpv over its pipe (`sub-add ... "select"`).
///
/// CONTRACT: `true` iff `VideoRoute::Mpv`, `video_subtitle_copy(path, track)` resolves to an
/// existing file (`track` `None`/out of range falls back to track 0), and `mpv_ipc::add_subtitles`
/// wrote the command. `false` for non-mpv routes, missing copy, or failed pipe write. Nothing is
/// relaunched, decoded or moved (`mpv_ipc::add_subtitles`). Callers: `reload_pinned_subtitles`,
/// `reload_adopted_subtitles`.
fn add_the_subtitles_to_the_player(path: &Path, pid: u32, track: Option<usize>) -> bool {
    if video_route(path) != VideoRoute::Mpv {
        return false;
    }
    let Some(copy) = video_subtitle_copy(path, track) else {
        return false;
    };
    if !mpv_ipc::add_subtitles(pid, &copy) {
        return false;
    }
    note_pin_trace!(
        "subtitle added without a restart pid {pid} file {}",
        path_name(&copy),
    );
    true
}

/// Single-slot preload marker: the film whose ready subtitle copy waits for its next relaunch
/// (`preload_the_subtitles_for_the_next_relaunch`). Another film's preload overwrites it;
/// `take_the_pending_subtitles` clears it only for the matching path. `None` = nothing pending.
static PRELOADED_SUBTITLES: Lazy<Mutex<Option<PathBuf>>> = Lazy::new(|| Mutex::new(None));

/// Mark `path`'s ready subtitle copy pending for its next relaunch and trace it; no-op if already
/// the pending film.
///
/// WHY not relaunch: ffplay can be told nothing, and a relaunch for a late copy alone would swap
/// the picture and decode the film a second time. Instead
/// `video_playback.rs::start_video_playback_where` builds the `-vf` chain from cached geometry,
/// which already names the copy (`video_launch::subtitle_filter`), so the next
/// `relaunch_pinned_player` draws it; that function clears the marker through
/// `take_the_pending_subtitles`. Callers: `reload_pinned_subtitles`, `reload_adopted_subtitles`
/// (non-mpv route only).
fn preload_the_subtitles_for_the_next_relaunch(path: &Path) {
    let already = PRELOADED_SUBTITLES
        .lock()
        .ok()
        .and_then(|pending| pending.clone());
    if already.as_deref() == Some(path) {
        return;
    }
    if let Ok(mut pending) = PRELOADED_SUBTITLES.lock() {
        *pending = Some(path.to_path_buf());
    }
    note_pin_trace!(
        "subtitle preloaded for the next relaunch file {}",
        path_name(path),
    );
}

/// Clear the pending preload marker iff it names `path` (the relaunch carrying it into the
/// picture); `true` then, `false` for another film, `None`, or poisoned lock.
fn take_the_pending_subtitles(path: &Path) -> bool {
    let Ok(mut pending) = PRELOADED_SUBTITLES.lock() else {
        return false;
    };
    if pending.as_deref() != Some(path) {
        return false;
    }
    *pending = None;
    true
}

/// Test-only reset of `PRELOADED_SUBTITLES` so each test starts with no pending film.
#[cfg(test)]
pub(super) fn clear_pending_subtitles() {
    if let Ok(mut pending) = PRELOADED_SUBTITLES.lock() {
        *pending = None;
    }
}

/// Answer a late subtitle copy for the pinned film (`src/ui/preview_window/event_loop.rs`,
/// `PreviewMessage::VideoSubtitlesReady` arm).
///
/// CONTRACT: `false` unless `current_media_type() == Some(MediaType::Video)` and the standing
/// pin's path equals `path`. Then:
/// - mpv route: `add_the_subtitles_to_the_player` writes `sub-add ... "select"` over the pipe and
///   returns `true` in place; on failure (no copy or failed write) returns `false` — an mpv film is
///   never relaunched for subtitles.
/// - non-mpv (ffplay): `preload_the_subtitles_for_the_next_relaunch(&pinned)` and returns `true`;
///   no player is begun now, the copy rides the next relaunch (no live `VIDEO_PID` required).
///
/// WHY the pin reloads and a hover does not: a hover whose copy was late was answered without
/// subtitles and is never begun again under the pointer (the next hover draws the copy,
/// `video_launch::subtitle_filter`); a pin is the film being watched, so the correction is made
/// once without changing hands or decoding twice. A copy still in progress is not this path.
///
/// Returns whether the copy was answered.
pub(super) fn reload_pinned_subtitles(path: &Path) -> bool {
    if current_media_type() != Some(MediaType::Video) {
        return false;
    }

    let Some((pinned, _, transport, _)) = pinned_playback_state() else {
        return false;
    };

    if pinned.as_path() != path {
        return false;
    }

    if add_the_subtitles_to_the_player(
        &pinned,
        VIDEO_PID.load(Ordering::SeqCst),
        transport.subtitle,
    ) {
        return true;
    }
    if video_route(&pinned) == VideoRoute::Mpv {
        // mpv is never preloaded/relaunched for subtitles: the add above failed (missing copy or
        // pipe write), so nothing to do.
        return false;
    }

    preload_the_subtitles_for_the_next_relaunch(&pinned);

    true
}

/// Answer a ready subtitle copy for a pin that took up a player begun before the copy was ready;
/// called right after the pin take-up (`src/ui/preview_window/event_loop.rs`,
/// `PreviewMessage::Pin` arm).
///
/// WHY: `reload_pinned_subtitles` handles a copy landing while the pin is up; a copy that landed
/// with no pin up has already spent its one message, and the hover player the pin takes up as it
/// stands predates it. Two facts gate the correction: `video_copy_ready(path)` (copy exists and
/// Subtitles switch on) and, for non-mpv players, `!player_draws_subtitles(path)` (the player was
/// launched without subtitles).
///
/// CONTRACT: `false` unless `MediaType::Video`, a pin on `path`, and a ready copy. mpv route:
/// `add_the_subtitles_to_the_player` over the pipe (`true` if written, else `false`). Non-mpv:
/// `false` when `player_draws_subtitles(path)`; else preloads via
/// `preload_the_subtitles_for_the_next_relaunch` and returns `true` (no relaunch now).
///
/// A copy still in progress is left to its `VideoSubtitlesReady` message.
pub(super) fn reload_adopted_subtitles(path: &Path) -> bool {
    if current_media_type() != Some(MediaType::Video) {
        return false;
    }

    let Some((pinned, _, transport, _)) = pinned_playback_state() else {
        return false;
    };

    if pinned.as_path() != path {
        return false;
    }

    if !video_copy_ready(path) {
        return false;
    }

    // mpv takes the copy over its pipe in place, no relaunch (`add_the_subtitles_to_the_player`).
    if add_the_subtitles_to_the_player(
        &pinned,
        VIDEO_PID.load(Ordering::SeqCst),
        transport.subtitle,
    ) {
        return true;
    }
    if video_route(&pinned) == VideoRoute::Mpv {
        return false;
    }

    if player_draws_subtitles(path) {
        return false;
    }

    // Non-mpv player that predates the copy: preload for the next relaunch rather than begin a
    // new player now; the picture is unchanged (same for a hover-host-adopted player).
    preload_the_subtitles_for_the_next_relaunch(&pinned);

    true
}

/// Promote the hover's already-running film host to the pin (`Some(host)`) and give the film the
/// pin's level, without launching or freezing a player.
///
/// CONTRACT: `pin_film_host::take_up_the_pin_film_host(Some(host))` keeps the same host, player
/// pid, source window/registration and playhead; `transport.started` was already written from
/// `video_hw::video_loop_playhead` at take-up (`pin_install.rs::take_up_pinned_window_with_facts`).
/// Then `mpv_ipc::set_volume(VIDEO_PID, pinned_volume_level())` (mpv pipe only); on a landed write,
/// `audio_guard::the_level_moved(pid, volume)`; `pin.volume.playing_at = volume` always.
///
/// Returns `true` iff `pin_film_host::film_host() == Some(host)` after the take-up. Caller:
/// `pin_lifecycle.rs::show_pinned_window` (ignores the answer).
pub(super) fn adopt_the_hovered_film_in_the_host(host: HWND) -> bool {
    unsafe { pin_film_host::take_up_the_pin_film_host(Some(host)) };
    if pin_film_host::film_host() != Some(host) {
        // Host gone between the take-up's read and this call (`take_up_the_pin_film_host`): no
        // film in the pin for the level below to be about.
        return false;
    }

    // `set_volume` also re-enables mpv's audio (`aid=auto`) when the hover launched muted at
    // volume 0 (`--aid=no`) and the pin has a level to hear.
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let volume = pinned_volume_level();
    let told = mpv_ipc::set_volume(pid, volume);
    if told {
        // Level just asked for becomes the audio guard's record: promotion switched the hover's
        // player to the pin road (`audio_guard::a_pin_took_it_over`), so a `Silent` read
        // re-asserts this level; level 0 records `Heard` (chosen silence, not a fault)
        // (`audio_guard::the_level_moved`).
        audio_guard::the_level_moved(pid, volume);
    }
    with_pin(|pin| pin.volume.playing_at = volume);

    true
}

/// Begin (or adopt) the pin's film in its film host at take-up, when the hover's host is not
/// directly promotable (`pin_lifecycle.rs::show_pinned_window` calls it after
/// `take_up_the_pin_film_host(None)`). Returns `true` only on the mpv arm, after
/// `begin_the_pinned_film_at_the_hovers_frame`; the caller then hides chrome, arms the handover
/// and returns.
///
/// CONTRACT (early `false`s): no pinned playback state; `the_film_is_shown_in_a_host(&path, None)`
/// false (also requires `pin_is_its_own_window()`); no `film_host()`; or
/// `the_pinned_player_was_begun_in_the_host()`.
/// `MediaType::Model`: no frame to freeze or playhead to carry — restarts at `0.0` with
/// `RestartReason::Engine` and `kind = Some(MediaType::Model)` (the explicit kind is what reaches
/// `f3d_player::launch`; `restart_pinned_player` passes `None`) and returns `false` (even with
/// `VIDEO_PID == 0`; `f3d_player`).
/// Otherwise `VIDEO_PID == 0` returns `false` (film not started).
/// `VideoRoute::Mpv`: `begin_the_pinned_film_at_the_hovers_frame(&path, content, seconds,
/// holding)` (hover frozen in place, `time-pos` read back, new mpv launched `--pause` on that frame;
/// tick swap `pin_film_host.rs::settle_pin_handover`) and returns `true`.
/// Non-mpv (ffplay): if `the_pinned_media_holds_the_player(VIDEO_PID)`, notes the unhosted player
/// into the host with `adopt_a_stranded_ffplay_into_the_pin_host` (monitor adopts its window when
/// it appears) and returns `false`; else relaunches a fresh ffplay in the host at `seconds`/
/// `holding` and returns `false`.
pub(super) fn begin_the_adopted_film_in_the_host() -> bool {
    let Some((path, content, transport, _)) = pinned_playback_state() else {
        return false;
    };

    if !pin_film_host::the_film_is_shown_in_a_host(&path, None)
        || pin_film_host::film_host().is_none()
        || pin_film_host::the_pinned_player_was_begun_in_the_host()
    {
        return false;
    }

    // Model: no frame to freeze and no playhead to carry; a viewer that died with its hover is
    // pid 0, and the pin restarts it at the band with `seconds = 0.0` (`f3d_player`).
    // GOTCHA: call `relaunch_pinned_player` with `Some(MediaType::Model)` directly —
    // `restart_pinned_player` passes `None`, and `start_video_playback_where` tests
    // `kind == Some(MediaType::Model)` literally, so `None` would launch the model through the
    // mpv/ffplay road instead of f3d.
    if current_media_type() == Some(MediaType::Model) {
        relaunch_pinned_player(
            &path,
            content,
            0.0,
            false,
            false,
            RestartReason::Engine,
            Some(MediaType::Model),
        );
        return false;
    }

    if VIDEO_PID.load(Ordering::SeqCst) == 0 {
        return false;
    }

    let seconds = pin_playhead(&transport).unwrap_or(0.0);
    let holding = transport.paused_at.is_some();

    // ffplay: cannot prove a frozen frame; adopts the player this pin's own media already holds
    // (`the_pinned_media_holds_the_player`) — same pid, same second, no restart at zero. A player
    // whose window is not published yet is noted and the monitor adopts it as it appears
    // (`adopt_a_stranded_ffplay_into_the_pin_host`).
    if video_route(&path) != VideoRoute::Mpv {
        if the_pinned_media_holds_the_player(VIDEO_PID.load(Ordering::SeqCst)) {
            pin_film_host::adopt_a_stranded_ffplay_into_the_pin_host(
                VIDEO_PID.load(Ordering::SeqCst),
                &path,
            );
            return false;
        }
        // Otherwise the hover's player is not the pin's: begin the pin's own once, in the host.
        restart_pinned_player(&path, content, seconds, holding, RestartReason::Engine);
        return false;
    }

    begin_the_pinned_film_at_the_hovers_frame(&path, content, seconds, holding);
    true
}

/// Whether `CURRENT_MEDIA` holds `pid` as its player (`video_process.id() == pid`): a player
/// this pin's media installed, not a hover's unhosted one. `false` with no media/process or
/// poisoned lock. Caller: `begin_the_adopted_film_in_the_host`.
fn the_pinned_media_holds_the_player(pid: u32) -> bool {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.video_process.as_ref().map(|process| process.id()))
    }) == Some(pid)
}

/// Apply `change` to the standing pin's `PinTransport` via `with_pin`; no-op with no pin or
/// poisoned `PIN_STATE` lock.
pub(super) fn update_pin_transport(change: impl FnOnce(&mut PinTransport)) {
    with_pin(|pin| change(&mut pin.transport));
}

/// Apply `change` to the standing pin's `PinFps` via `with_pin`; no-op with no pin or poisoned
/// `PIN_STATE` lock.
pub(super) fn update_pin_fps(change: impl FnOnce(&mut PinFps)) {
    with_pin(|pin| change(&mut pin.fps));
}

/// Current pace of the standing pin (`PinFps::pace`, whole frames/s: glide `target` ->
/// `fps_from_wheel_units(applied)`, else `wanted.unwrap_or(detected.round().max(1.0))`, min 1);
/// `None` with no pin. No tray fallback (`current_animated_fps_max` is the caller's ceiling).
/// Callers: `event_loop.rs` tick, `pin_input.rs::pinned_fps_drag`, tests.
pub(super) fn pin_fps_pace() -> Option<u32> {
    pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.fps.pace()))
}

/// Toggle the pinned sound: hold it where it stands or set it going again.
///
/// Callers: `toggle_the_player_on_screen` (`PinToggle::Audio`; Space/toggle key) and the card's
/// Play button (`pin_chrome_layout.rs::ask_pin_audio_toggle` -> `settle_pinned_audio_toggle`).
///
/// CONTRACT: no-op unless `pinned_media_owner` and `audio_track::playable(path)` resolve. Player is
/// `audio_engine.rs::playing_player(path, &track)` (a measured normalization gain can force
/// `Player::Ffmpeg` over a probed `Native`), the same player `audio_clock` measures.
/// - `Native`: `paused.is_some()` means the engine session is already gone (card held at file end
///   by the `pinned_native_audio_end` Held arm in `event_loop.rs`): restart from 0.0 via
///   `video_player::play_audio(path, pinned_audio_level(), 0.0, pin_audio_loops())`, `*paused =
///   None`. Else `video_player::set_paused(!a_sound_that_is_held(*paused, Native,
///   video_player::is_paused()))` (ask `is_paused`, not `is_playing`: a held session still reports
///   playing). No clock field written.
/// - `Ffmpeg` (ffplay): held (`*paused = Some(from)`) -> `restart_pinned_audio(path, from)`; `Some`
///   sets `*started = Some(now)`, `*offset = from`, `*paused = None`; `None` leaves the card held.
///   No player (`*started == None`, `*paused == None`) -> return before the dirty flag. Playing ->
///   `played = audio_clock(path, *started, *offset, None).0.unwrap_or(0.0)`, `kill_player_process`
///   under `CURRENT_MEDIA`, `*started = None`, `*offset = played`, `*paused = Some(played)`.
///
/// ORDER: pin lock -> `CURRENT_MEDIA` (`pinned_media_owner`/`pinned_audio_level` drop the pin lock
/// before `CURRENT_MEDIA` is taken). End stores `AUDIO_CARD_DIRTY` (Release) for instant repaint.
/// Distinct from `Pin Mode → Pause on Minimize` parking (`pin_bubble.rs::bubble_playback_to_park`),
/// which shares the player mechanics, not the trigger.
pub(super) fn toggle_pinned_audio(
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
) {
    let Some((path, _)) = pinned_media_owner() else {
        return;
    };

    // Player actually playing `path` (`playing_player`: a measured normalization gain forces
    // `Ffmpeg`); `audio_clock` measures the same player.
    let Some(track) = audio_track::playable(&path) else {
        return;
    };

    match playing_player(&path, &track) {
        Player::Native => {
            // Card held at file end (`pinned_native_audio_end` Held arm in `event_loop.rs` stopped
            // the engine and left the card at 0:00): restart from the top at the pin's level and
            // loop rule rather than lifting a hold that does not exist.
            if paused.is_some() {
                video_player::play_audio(&path, pinned_audio_level(), 0.0, pin_audio_loops());
                *paused = None;
            } else {
                // `is_paused`, not `is_playing`: a held engine session still reports playing,
                // so asking that would re-pause it forever. `set_paused(true)` with no session
                // is a no-op rather than starting a sound nobody asked for.
                let held = a_sound_that_is_held(*paused, Player::Native, video_player::is_paused());

                video_player::set_paused(!held);
            }
        }
        Player::Ffmpeg => {
            if let Some(from) = *paused {
                // Held ffplay sound let go: new player at the held second. A failed spawn
                // (`restart_pinned_audio` returns `None`) leaves the card held.
                if restart_pinned_audio(&path, from).is_some() {
                    *started = Some(Instant::now());
                    *offset = from;
                    *paused = None;
                }
            } else if started.is_none() {
                // No ffplay player (decoder never got one / file unplayable): nothing to hold, key
                // does nothing; early return also skips the dirty flag.
                return;
            } else {
                // Playing: end the player; the second it reached becomes the held card position.
                let played = audio_clock(&path, *started, *offset, None).0.unwrap_or(0.0);
                if let Ok(mut current) = CURRENT_MEDIA.lock() {
                    if let Some(media) = current.as_mut() {
                        kill_player_process(media);
                    }
                }

                *started = None;
                *offset = played;
                *paused = Some(played);
            }
        }
    }

    // Card moved to a new second: force repaint now instead of waiting for the clock cadence
    // (`AUDIO_CARD_DIRTY`).
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Which pinned playback a play/pause press targets, derived from the media on screen
/// (`pin_toggle_target`) and not from the key: the same Space is video transport pause for a film
/// and card-clock pause for a sound.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinToggle {
    /// A film (`Video` or `NativeVideo`): `toggle_pinned_playback` (transport bar Play).
    Video,
    /// A sound: `toggle_pinned_audio` (sound card Play; the clock behind its card).
    Audio,
    /// No playback toggle (static/animated picture, page, document, no media): press is a no-op.
    None,
}

/// Route a play/pause press for a file of `kind`: `Video`/`NativeVideo` -> `PinToggle::Video`,
/// `Audio` -> `PinToggle::Audio`, everything else (pictures incl. animated, pages, documents,
/// `None`) -> `PinToggle::None`.
///
/// Pure (no window/state read). Callers: `toggle_the_player_on_screen` (`toggle_pinned_by_key`) and
/// `a_space_shortcut_is_in_charge_of` (`!= None`). `None` means the key is not a playback toggle.
pub(super) fn pin_toggle_target(kind: Option<MediaType>) -> PinToggle {
    match kind {
        Some(MediaType::Video) | Some(MediaType::NativeVideo) => PinToggle::Video,
        Some(MediaType::Audio) => PinToggle::Audio,
        // Not routed to either player: pictures (even animated, drawn by this app's loop),
        // pages/documents, no media. A sound without a live player is still `Audio` above; its
        // own toggle decides no-op (`toggle_pinned_audio`).
        _ => PinToggle::None,
    }
}

/// Whether a file of `kind` has its own Space shortcut (video or sound):
/// `pin_toggle_target(kind) != PinToggle::None`.
///
/// CONTRACT: read by `src/ui/preview_window/pin_geometry.rs::pin_command_request`
/// (`PinCommand::PinKey`): true and `Prioritize Shortcuts` off -> the pin key toggles playback
/// instead of ending the pin; false (picture/page/document/no media) -> the pin key ends the pin.
/// (A collapsed pin restores before this arm.)
/// The bubble answers the same conflict via `pin_bubble.rs::bubble_space_command`
/// (`bubble_space_toggles`); a document page's Space stays the page's
/// (`src/shell/key_input.rs::pin_shortcut_is_the_pins_in_a_document`).
pub(super) fn a_space_shortcut_is_in_charge_of(kind: Option<MediaType>) -> bool {
    pin_toggle_target(kind) != PinToggle::None
}

/// Answer a play/pause pressed in a pinned window or its collapsed bubble: route by the media
/// kind on screen to the same toggle its bar/card control runs.
///
/// CONTRACT: `Video`/`NativeVideo` -> `toggle_pinned_playback` (the transport bar Play control:
/// `src/ui/preview_window/pin_input.rs::pinned_transport_press` arms,
/// `pinned_transport_release` calls it); `Audio` -> `toggle_pinned_audio` (the card Play button:
/// `pin_chrome_layout.rs::ask_pin_audio_toggle` -> `settle_pinned_audio_toggle`); any other kind /
/// no media -> no-op (Space is swallowed, never forwarded to `DefWindowProcW`; see
/// `src/ui/preview_window/window_proc.rs`, `WM_KEYDOWN`). No setting turns this off.
///
/// Callers: `pin_geometry.rs::pin_command_request` for `PinCommand::TogglePlayback`, and for
/// `PinCommand::PinKey` when Space is the pin key and `Prioritize Shortcuts` is off. Input arrives
/// only from the pin window proc or the keyboard hook while the pin owns the caret
/// (`window_proc.rs::{pinned_key_command, hook_pin_key_command}`,
/// `src/shell/key_input.rs::pin_owns_caret`).
pub(super) fn toggle_pinned_by_key(
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
) {
    // Collapsed pin: a standing park (written by `settle_bubble_playback` from the
    // `Pause on Minimize` switches `pin_pause_video`/`pin_pause_audio`) is given back the way a
    // restore tick gives it back (`put_back_bubble_playback` + clear); no park -> ordinary
    // play/pause on the player behind the window. `bubble_run = true` in both cases makes
    // `settle_bubble_playback` skip re-parking this tick (a park written a tick later would undo
    // the press); `pin_bubble.rs::restore_pin` clears it.
    if pin_is_collapsed() {
        if let Some(park) = pin_bubble_pause() {
            put_back_bubble_playback(park, started, offset);
            update_pin_bubble_pause(None);
        } else {
            toggle_the_player_on_screen(started, offset, paused);
        }
        with_pin(|pin| pin.bubble_run = true);
        return;
    }

    toggle_the_player_on_screen(started, offset, paused);
}

/// Toggle the player behind the file on screen: `pin_toggle_target(current_media_type())` ->
/// `toggle_pinned_playback` (`Video`), `toggle_pinned_audio` (`Audio`), no-op (`None`).
fn toggle_the_player_on_screen(
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
) {
    match pin_toggle_target(current_media_type()) {
        PinToggle::Video => {
            // Same `pinned_playback_state()` read as the bar Play control
            // (`src/ui/preview_window/pin_input.rs::pinned_transport_release`): `None` -> no-op.
            if let Some((path, content, transport, _)) = pinned_playback_state() {
                toggle_pinned_playback(&path, content, transport);
            }
        }
        PinToggle::Audio => toggle_pinned_audio(started, offset, paused),
        PinToggle::None => {}
    }
}

/// End the pinned sound's FFmpeg player and begin a new one at `from` seconds: a resume from a
/// key hold, a card-bar seek, or a take-up rule change.
///
/// CONTRACT: returns the start `Instant` (`Some(Instant::now())`) only if a player came up
/// (`start_audio_playback_at` true and `media.video_process.is_some()`); `None` for no playable
/// track, no `CURRENT_MEDIA` entry/poisoned lock, or a failed spawn — never an old clock.
/// Callers: `toggle_pinned_audio` (resume), `take_up_pinned_audio` (rule change),
/// `pin_chrome_layout.rs::settle_pinned_audio_seek`.
///
/// WHY a new player: ffplay takes its position only at spawn (`-ss`,
/// `audio_engine.rs::start_audio_player`) and cannot be told to move once running.
/// `kill_player_process` ends the current player first: `start_audio_playback_at` overwrites
/// `media.video_process` without killing it, so an un-killed player would overlap the new one.
pub(super) fn restart_pinned_audio(path: &Path, from: f64) -> Option<Instant> {
    // UNIT: percent 0..=100. Read `pinned_audio_level()` BEFORE `CURRENT_MEDIA`: it takes the
    // pin lock and the order is pin -> media (`pinned_audio_chrome`). WHY pin level: a card knob
    // followed by a seek must not restart the sound at the tray `Volume → Audio` level.
    let volume = pinned_audio_level();

    let mut current = CURRENT_MEDIA.lock().ok()?;
    let media = current.as_mut()?;

    kill_player_process(media);

    if !start_audio_playback_at(path, media, from, volume) || media.video_process.is_none() {
        return None;
    }

    Some(Instant::now())
}

/// Re-begin a pinned sound taken up mid-play when the hover's loop rule and the pin's
/// `End of File` disagree (`a_taken_up_sound_is_begun_again`), so the pin can govern its end.
///
/// WHY: the take-up inherits the hover's player; no new player starts (`event_loop.rs`
/// `PreviewMessage::Pin`). Hover start read `current_audio_loop()`, the pin reads
/// `pin_audio_loops()` (`pin_mode_audio_end_of_file`, default `Loop`). A self-looping player
/// never exits (ffplay `-loop`, or the media engine begun with `SetLoop(true)` — which loops the
/// whole source even from a remembered mid-file start), so the pin's rule is never read; for
/// ffplay `audio_clock` (which asks `pin_audio_loops()`) also clamps the card at the file end
/// from pass one.
///
/// CONTRACT: no-op when `audio_track::playable` is `None` or `paused.is_some()` (FFmpeg player
/// killed by a key hold), or when the rules agree (`a_taken_up_sound_is_begun_again`). `played` =
/// `audio_clock(..).0`. If `a_pass_end_is_owed` (needs re-begin && `played` past 0.5 s && duration
/// known && `duration - played` > 0.5 s) -> `owe_a_pass_end(path, played)`;
/// `audio_engine.rs::end_a_sound_a_pin_took_up` applies the pin's rule at the seam. Else restart at
/// `played`: `Player::Native` -> `video_player::play_audio(.., pinned_audio_level(), played,
/// pin_audio_loops())` (`play_audio` stops the old session and sets the engine loop flag, which is
/// only settable at start; engine owns its clock, `*started` untouched, `*offset = played`);
/// `Player::Ffmpeg` -> `*started = restart_pinned_audio(path, played); *offset = played;`.
pub(super) fn take_up_pinned_audio(
    path: &Path,
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: Option<f64>,
) {
    // No playable track (nothing will decode it), or an FFmpeg player ended by a key hold
    // (`paused.is_some()`): nothing to re-begin.
    let Some(track) = audio_track::playable(path) else {
        return;
    };
    if paused.is_some() {
        return;
    }

    let hover_loops = current_audio_loop();
    let player = playing_player(path, &track);

    if !a_taken_up_sound_is_begun_again(player, hover_loops, pin_audio_loops(), *offset) {
        return;
    }

    let played = audio_clock(path, *started, *offset, None).0.unwrap_or(0.0);

    // More than `A_PASS_END_MARGIN` (0.5 s) of file left with a known duration, and already past
    // it: owe the pass end (`owe_a_pass_end`) so the tick applies the pin's rule at the seam; a
    // restart mid-phrase is the audible gap. Unknown duration, <= 0.5 s left, or a take-up in the
    // first 0.5 s (no wrap baseline to read) -> restart now (inaudible that early; next tick
    // anyway at the end).
    if a_pass_end_is_owed(
        player,
        hover_loops,
        pin_audio_loops(),
        *offset,
        played,
        track.duration,
    ) {
        owe_a_pass_end(path, played);
        return;
    }

    match player {
        Player::Native => {
            video_player::play_audio(path, pinned_audio_level(), played, pin_audio_loops());
            // Engine seeks itself to `played` (`play_audio`), so only the offset record is
            // written here; the clock stays the engine's (`audio_clock`: Native + `started == None`).
            *offset = played;
        }
        // FFmpeg: ended and begun at `played`; `restart_pinned_audio` answers `None` on failure,
        // stored into `*started` so no old clock keeps counting (`audio_clock` then reports no
        // position).
        Player::Ffmpeg => {
            *started = restart_pinned_audio(path, played);
            *offset = played;
        }
    }
}

/// Whether a taken-up sound must be begun again for the pin's `End of File` to reach it:
/// `a_player_loops_itself(player, hover_loops, from) && !a_player_loops_itself(player, pin_loops,
/// from)`.
///
/// CONTRACT: pure (no player/file/engine). Compares what each switch makes of the actual player,
/// not the switches: for `Player::Ffmpeg` a mid-file start (`from > 0.0`) is not self-looping
/// however the switch is set (`audio_engine.rs::player_loops_itself`: ffplay `-loop` returns to its
/// `-ss` start), so both sides agree; for `Player::Native` `engine.SetLoop(loop_)` loops the whole
/// source whatever second playback started at, so a hover's `true` and a pin's `false` disagree at
/// ANY `from` — the mid-file case is the ordinary one with `Audio Seek = Remember`, and treating
/// it as agreement left the engine looping forever under `End of File = Jump/Pause`.
/// XREF: `take_up_pinned_audio`; `pinned_pass_end` is the same pure-rule shape.
pub(super) fn a_taken_up_sound_is_begun_again(
    player: Player,
    hover_loops: bool,
    pin_loops: bool,
    from: f64,
) -> bool {
    a_player_loops_itself(player, hover_loops, from)
        && !a_player_loops_itself(player, pin_loops, from)
}

/// Level (`UNIT: percent 0..=100`) a pinned sound starts at: `pinned_level(true)` ->
/// `pin_chrome_layout.rs::pin_level_for(pin.volume, true)` (pin's own `PinVolume` level when
/// held for audio; else detached/kept/tray `Volume → Audio`). WHY: a card knob survives restart.
pub(super) fn pinned_audio_level() -> u32 {
    pinned_level(true)
}

/// Duration (`UNIT: seconds`) of a pinned sound for the card bar's seek aim
/// (`src/ui/preview_window/pin_input.rs::pinned_audio_control_press`):
/// `audio_clock(path, None, 0.0, None).1` -> file's own length, engine duration fallback on the
/// Native route; `None` if not playable. Same value the card clock measures against.
pub(super) fn pinned_audio_duration(path: &Path) -> Option<f64> {
    audio_clock(path, None, 0.0, None).1
}

/// Generation of pinned-player relaunches: `relaunch_pinned_player` bumps it (`fetch_add(1)`)
/// before reaping the previous in-flight player and before spawning its own; `note_pinned_relaunch`
/// tags the new record with it; `current_pinned_generation` loads it Acquire.
///
/// WHY: two relaunches can be in flight at once (a seek's and a subtitle copy's); the generation
/// stops the earlier one's replacement publishing at a stale box. Superseded players are killed on
/// bump (`reap_superseded_relaunch`); only a current generation is placed/shown.
pub(super) static PIN_PLAYER_GENERATION: AtomicU64 = AtomicU64::new(0);

/// A relaunch awaiting publication (player spawned, picture not yet handed over): `pid` is what
/// `reap_superseded_relaunch` kills; `generation` is the `PIN_PLAYER_GENERATION` value at spawn
/// (`pending_relaunch_is_current`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct PendingPinnedRelaunch {
    pub(super) pid: u32,
    pub(super) generation: u64,
}

/// In-flight relaunch awaiting its source's picture (`pending_pinned_relaunch` returns `None`
/// when empty or poisoned).
pub(super) static PIN_PENDING_RELAUNCH: Lazy<Mutex<Option<PendingPinnedRelaunch>>> =
    Lazy::new(|| Mutex::new(None));

/// Current relaunch generation, loaded Acquire from `PIN_PLAYER_GENERATION`.
pub(super) fn current_pinned_generation() -> u64 {
    PIN_PLAYER_GENERATION.load(Ordering::Acquire)
}

/// Record `pid` as the in-flight relaunch, tagged with `current_pinned_generation()`; `pid == 0`
/// (launch failed) clears the record instead of leaving a pid nothing can publish. Recovers poison.
pub(super) fn note_pinned_relaunch(pid: u32) {
    let mut pending = PIN_PENDING_RELAUNCH
        .lock()
        .unwrap_or_else(|pending| pending.into_inner());
    if pid == 0 {
        *pending = None;
    } else {
        *pending = Some(PendingPinnedRelaunch {
            pid,
            generation: current_pinned_generation(),
        });
    }
}

/// Copy of the in-flight relaunch, if any (`None` also on a poisoned lock).
pub(super) fn pending_pinned_relaunch() -> Option<PendingPinnedRelaunch> {
    PIN_PENDING_RELAUNCH
        .lock()
        .ok()
        .and_then(|pending| *pending)
}

/// Forget the in-flight relaunch: swap consumed it (`settle_the_published_relaunch`), kill reaped
/// it (`reap_superseded_relaunch`), or take-up/pin end handed it to `retire_orphaned_player`.
pub(super) fn clear_pending_pinned_relaunch() {
    if let Ok(mut pending) = PIN_PENDING_RELAUNCH.lock() {
        *pending = None;
    }
}

/// Kill the superseded in-flight relaunch where it stands and forget it only where death is
/// confirmed; answers the reaped pid (`Some`) or `None` (nothing pending, source is the picture,
/// or kill not yet confirmed -> record left for retry).
///
/// CONTRACT: never kills a player that is the picture: `pin_film_thumbnail::the_source_is_standing(pid)`
/// clears the record and returns `None` — ending it would black the band until a decode (see
/// `video_retire.rs::retire_replaced_player`). An unconfirmed kill stays pending for the next path
/// to retry; `reconcile_swap_take_up` and `pin_lifecycle.rs::end_pin_beside_the_state` hand any
/// leftover to `video_retire.rs::retire_orphaned_player` before clearing. Callers:
/// `relaunch_pinned_player`, `reconcile_swap_take_up`, `show_current_replacement`,
/// `revalidate_shown_replacement`, `pin_lifecycle.rs::end_pin_beside_the_state`.
pub(super) fn reap_superseded_relaunch() -> Option<u32> {
    let stale = pending_pinned_relaunch()?;
    if pin_film_thumbnail::the_source_is_standing(stale.pid) {
        // Record names the standing picture: forget it, never kill it; its replacement retires it
        // (`video_retire.rs::retire_replaced_player`).
        clear_pending_pinned_relaunch();
        return None;
    }
    let killed = kill_superseded_player(stale.pid).then_some(stale.pid);
    if let Some(pid) = killed {
        // Confirmed kill: this player never reached the screen, the host's picture is untouched,
        // and the relaunch that superseded it is the one in flight (`relaunch_pinned_player`).
        note_pin_trace!("relaunch superseded before it stood pid {pid}");
        clear_pending_pinned_relaunch();
    }
    killed
}

/// The published replacement (`pid`) is now the picture: clear `PIN_PENDING_RELAUNCH` iff it
/// still names `pid` (a newer relaunch's record is left alone).
///
/// WHY: a record left naming the published player makes the next `reap_superseded_relaunch` kill
/// the standing source and black the band for a decode. Callers:
/// `pin_film_thumbnail::hand_the_picture_over` (hosted swap) and `show_current_replacement`
/// (top-level player window shown).
pub(super) fn settle_the_published_relaunch(pid: u32) {
    if pending_pinned_relaunch().is_some_and(|pending| pending.pid == pid) {
        clear_pending_pinned_relaunch();
    }
}

/// Whether nothing is in flight or the in-flight record's generation equals
/// `current_pinned_generation()`: the gate for showing/placing a replacement (`unwrap_or(true)`).
pub(super) fn pending_relaunch_is_current() -> bool {
    pending_pinned_relaunch()
        .map(|pending| pending.generation == current_pinned_generation())
        .unwrap_or(true)
}

/// Place and show a replacement iff its generation is current (`pending_relaunch_is_current`);
/// a superseded generation is refused and its kill retried via `reap_superseded_relaunch`.
///
/// GOTCHA: the gate and `ensure_video_window_topmost` are not atomic. `VIDEO_PID` and `VIDEO_HWND`
/// are independent atomics (the loop publishes the pid via `ffplay_window.rs::note_player_process`;
/// the monitor thread publishes the handle via `apply_noactivate_to_hwnd`), so a bump between gate
/// and show still places+shows a condemned window (one `place_player_window` `SetWindowPos` +
/// `ShowWindow`). Bound: `revalidate_shown_replacement(pid)` runs immediately after and hides it
/// (only while `VIDEO_PID == pid`) and retries the kill.
///
/// Also clears the in-flight record (`settle_the_published_relaunch`) unless the film is hosted
/// (`pin_film_host::the_pinned_player_was_begun_in_the_host`: its swap clears it in
/// `pin_film_thumbnail::hand_the_picture_over`).
pub(super) fn show_current_replacement(pid: u32, content: ScreenRegion) {
    if !pending_relaunch_is_current() {
        let _ = reap_superseded_relaunch();
        return;
    }

    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        (content.2 - content.0).max(1),
        (content.3 - content.1).max(1),
    );
    // Top-level window shown => relaunch published. Hosted film: `ensure_video_window_topmost`
    // does not show it; the thumbnail swap clears the record (`pin_film_thumbnail::hand_the_picture_over`).
    if !pin_film_host::the_pinned_player_was_begun_in_the_host() {
        settle_the_published_relaunch(pid);
    }
    revalidate_shown_replacement(pid);
}

/// Re-check a just-shown replacement against the gate and un-show a condemned one.
///
/// Only the shown pid is hidden (`VIDEO_PID == pid`); if a newer relaunch has published, `VIDEO_PID`
/// names it and this touches nothing. When superseded, retries `reap_superseded_relaunch` so the
/// kill is not dropped. Second half of `show_current_replacement`'s gate-to-show race.
pub(super) fn revalidate_shown_replacement(pid: u32) {
    if pending_relaunch_is_current() {
        return;
    }
    if pid != 0 && VIDEO_PID.load(Ordering::Acquire) == pid {
        hide_pinned_player_window();
    }
    let _ = reap_superseded_relaunch();
}

/// Whether `PIN_PENDING_RELAUNCH` holds a relaunch not yet published: `true` from
/// `note_pinned_relaunch(pid)` until `settle_the_published_relaunch`/reap.
///
/// Callers: `event_loop.rs` skips `loop_ended_pinned_player` while true (a supersede-kill leaves
/// the clock near the end with no player; don't misread it as end/failure or stack a relaunch);
/// `ffplay_window.rs` monitor polls at the start cadence while true to find the replacement window.
pub(super) fn a_relaunch_is_in_flight() -> bool {
    pending_pinned_relaunch().is_some()
}

/// Drop state belonging to the outgoing file before `install_pinned_media` writes the incoming
/// one (`src/ui/preview_window/pin_install.rs::install_pinned_media` runs this first).
///
/// The take-up builds the pin whole, so old pin drag fields go with it; these are beside the pin
/// and not reconciled by a take-up:
/// - `PIN_BOX_REQUEST`: a resize drag end wrote the outgoing file's box; the loop's next tick
///   turns it into `PreviewMessage::PinBox`, which would lay the incoming file out at the old rect
///   (`drain_pin_box_request`).
/// - `PICTURE_HELD_ON_ITS_FRAME`: a hold left set freezes the new played picture forever
///   (`hold_the_picture_on_its_frame(false)`).
/// - Drag aims/buttons: `PinFps` `seeking`/`seeking_frame` (track aim), `dragging`/`held` (FPS
///   slider drag), `PinTransport` `seeking`/`pressed` (film aim / bar button) are the outgoing
///   file's places/state.
/// - `pin_scrub::forget()` + `pin_index::forget()`: decoded frame runs cached for the outgoing file.
/// - In-flight relaunch: `reap_superseded_relaunch`; a kill not yet confirmed is handed to
///   `retire_orphaned_player` and cleared (nothing will publish it). Same pattern as
///   `pin_lifecycle.rs::end_pin_beside_the_state`.
pub(super) fn reconcile_swap_take_up() {
    drain_pin_box_request();

    // Static hold from the outgoing file's track drag: clear it, or the incoming played picture
    // stays frozen (`hold_the_picture_on_its_frame`).
    hold_the_picture_on_its_frame(false);
    // Drag aims/buttons still armed belong to the outgoing file (`PinFps`, `PinTransport`): a
    // track/bar drag landing across the swap would paint/seek the incoming file at the old frame
    // or second. Clear them on the outgoing pin before the take-up replaces it.
    with_pin(|pin| {
        pin.fps.seeking = None;
        pin.fps.seeking_frame = None;
        pin.fps.dragging = false;
        pin.fps.held = None;
        pin.transport.seeking = None;
        pin.transport.pressed = None;
    });
    // Decoded frame runs for the outgoing file: `pin_scrub` (remembered media frames) and
    // `pin_index` (background index walk; also cancels it via `INDEX_WALK`).
    pin_scrub::forget();
    pin_index::forget();

    if pending_pinned_relaunch().is_some() {
        let _ = reap_superseded_relaunch();
        if let Some(still) = pending_pinned_relaunch() {
            retire_orphaned_player(still.pid);
            clear_pending_pinned_relaunch();
        }
    }
}

/// Clear `PIN_BOX_REQUEST`: a resize drag end's box for the outgoing file
/// (`pin_drag.rs::finish_pin_drag`, also text-page screen-height change). The loop tick is the
/// only reader and turns it into `PreviewMessage::PinBox` on its next turn; left standing across
/// a swap it lays the incoming file out at the outgoing rect (`reconcile_swap_take_up`).
pub(super) fn drain_pin_box_request() {
    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = None;
    }
}

/// Whether a press on a film transport bar's track arms a seek: `seeking.is_some()` where
/// `seeking = pin_input.rs::pin_seconds_at(transport, share)`.
///
/// CONTRACT: `false` -> `pin_input.rs::pinned_transport_press` returns before `SetCapture`/arming
/// (`transport.seeking` stays `None`), so a bar drawn before the probe fills `PinTransport::duration`
/// claims no press that has no second to seek to.
pub(super) fn seek_press_arms(seeking: Option<f64>) -> bool {
    seeking.is_some()
}

/// Playhead (`UNIT: seconds` from frame 0 of the timeline) of a played picture for its bar/clock
/// (`src/ui/preview_window/paint.rs::pinned_paint`): `fps.seeking` `Some(share)` -> linear
/// `timeline.seconds() * share.clamp(0.0, 1.0)` (drag under the hand, not a frame start); `None` ->
/// `timeline.begins_at(MediaData::current_frame_of_file())`. `None` without a pin owner, timeline
/// (`src/formats/animation_frames.rs::timeline`) or current frame.
pub(super) fn pin_frame_playhead(seeking: Option<f64>) -> Option<f64> {
    let (path, _) = pinned_media_owner()?;
    let timeline = crate::formats::animation_frames::timeline(&path)?;
    if seeking.is_some() {
        return seeking.map(|share| timeline.seconds() * share.clamp(0.0, 1.0));
    }

    // `current_frame_of_file` ignores `shown_for_the_hand`: the playhead stays on the media's own
    // frame, and `begins_at` maps its file index to the start second of that frame.
    let frame = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.current_frame_of_file())
    })?;

    Some(timeline.begins_at(frame))
}

/// File frame index a played picture's transport bar dragged to `share` (0.0..=1.0) lands on:
/// `FrameTimeline::index_at_share` over `src/formats/animation_frames.rs::timeline(path)`
/// (time-based, not count-based). `None` when `pinned_media_owner` is `None`, the timeline was not
/// walked (non-container/over budget/zero delays/truncated per `animation_frames.rs`), or
/// `frames() <= 1` (nothing to seek). `None` declines the press in
/// `pin_input.rs::pinned_transport_press`; drag/release have nothing to show/settle.
pub(super) fn pin_frame_share(share: f64) -> Option<usize> {
    let (path, _) = pinned_media_owner()?;
    let timeline = crate::formats::animation_frames::timeline(&path)?;
    (timeline.frames() > 1).then(|| timeline.index_at_share(share))
}

/// Total frames of the pinned picture's timeline (`timeline(path).frames()`), for the drag
/// readout `(frame + 1, total)` in `paint.rs::pinned_paint`; `None` without owner/timeline.
pub(super) fn animation_total() -> Option<usize> {
    let (path, _) = pinned_media_owner()?;

    crate::formats::animation_frames::timeline(&path).map(|timeline| timeline.frames())
}

/// Whether a track drag on a played picture's bar freezes the media's own frame advance
/// (`event_loop.rs` tick skips `MediaData::advance_frame`). Set by
/// `pin_input.rs::pinned_transport_press`, cleared at release/capture-loss/swap/take-up/teardown.
///
/// WHY a process-wide atomic, not a `MediaData` field: a box change installs a new media
/// (`pin_install.rs::keep_animation_place`) and a flag on the replaced media would not carry;
/// every take-up clears it (`pin_install.rs::take_up_pinned_window_with_facts`).
static PICTURE_HELD_ON_ITS_FRAME: AtomicBool = AtomicBool::new(false);

/// Freeze the played picture on its current media frame (`true`) or release it (`false`).
///
/// CONTRACT: on transition held -> released (`was_held && !held`) resets
/// `MediaData::last_frame_time = Instant::now()` so `advance_frame` does not catch up through
/// every frame the hold delayed. Called `true` by `pin_input.rs::pinned_transport_press`; `false`
/// by `pin_input.rs::pinned_transport_release`, `pin_drag.rs::pin_capture_lost`,
/// `reconcile_swap_take_up`, `pin_install.rs::take_up_pinned_window_with_facts`, and
/// `pin_lifecycle.rs::end_pin_beside_the_state`.
pub(super) fn hold_the_picture_on_its_frame(held: bool) {
    let was_held = PICTURE_HELD_ON_ITS_FRAME.swap(held, Ordering::AcqRel);
    if held || !was_held {
        // Taken up, or released when nothing was held: clock already current, nothing to reset.
        return;
    }

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.last_frame_time = Instant::now();
        }
    }
}

/// Whether the track drag holds the played picture (`PICTURE_HELD_ON_ITS_FRAME`, Acquire).
/// Asked by `event_loop.rs`'s tick under `CURRENT_MEDIA` before `advance_frame`; must stay a
/// plain atomic load (no lock, or it would re-enter the held media mutex).
pub(super) fn picture_is_held_on_its_frame() -> bool {
    PICTURE_HELD_ON_ITS_FRAME.load(Ordering::Acquire)
}

/// Show `frame` (file index) of the pinned picture's own file on screen, answering whether that
/// exact frame is now on screen. Never replaces `CURRENT_MEDIA`.
///
/// ORDER (cheapest first):
/// 1. `MediaData::show_the_frame(frame)` — frame in the media's decoded run -> playhead moved,
///    `shown_for_the_hand = None`, `true`; stream plays on from there.
/// 2. `pin_index::at(path, frame)` or `pin_scrub::at(path, frame)` — exact frame decoded before
///    -> `shown_for_the_hand = Some(held)`, playhead/stream untouched, `true`.
/// 3. Nearest frame across media run (`nearest_frame_to`), `pin_index::nearest`, `pin_scrub::nearest`
///    (ties favour the media's own run): own -> playhead moved; borrowed -> `shown_for_the_hand`
///    painted beside. Returns `at == frame` (`false` = nearest shown, not the named frame; or no
///    media/owner/nearest).
///
/// `false` is the caller's cue that the named frame is not shown; `settle_the_picture_on` settles
/// on the run after the hand lets go.
pub(super) fn show_the_frame_of_the_file(frame: usize) -> bool {
    // ORDER: `pinned_media_owner()` takes and drops the pin lock, THEN `CURRENT_MEDIA` is locked in
    // `show_the_frame_of`: global order is pin -> media (`toggle_pinned_playback`,
    // `pinned_audio_chrome`); holding media while asking pin would invert it.
    let Some((path, _)) = pinned_media_owner() else {
        return false;
    };

    show_the_frame_of(&path, frame)
}

/// `show_the_frame_of_the_file` for a caller that already holds the file `path`: the media's run,
/// `pin_index`, `pin_scrub` (same three-step order as `show_the_frame_of_the_file`).
///
/// GOTCHA: never cancel the media's stream here. A partly filled run is what a release plays on
/// from, and a cancelled pass that never delivered the file head is a tail-only run with no frame
/// to wrap to (`MediaData::frame_of_file_start` `None` -> `advance_frame` holds the last frame).
pub(super) fn show_the_frame_of(path: &Path, frame: usize) -> bool {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return false;
    };
    let Some(media) = media.as_mut() else {
        return false;
    };

    // A run that already holds `frame` (decoded or merged) answers directly, even if streaming is
    // unfinished: a box change merges the old complete run with the new box's frames by file_index
    // (`pin_install.rs::keep_animation_place` -> `merge_the_run`), so every file place the old run
    // held is still a frame here. Waiting for the whole file made a post-resize drag imprecise
    // until the stream finished.
    if media.show_the_frame(frame) {
        media.shown_for_the_hand = None;
        return true;
    }

    // Exact frame from the background index (`pin_index.rs`: GIF/APNG/WebP whole-run walk paid
    // once per pin/box, not per press, keyed by path/version/proxy size) or frames the scrub kept
    // (`pin_scrub.rs`: frames landed from install/take-up/relayout). Both are borrowed via
    // `shown_for_the_hand`; the media's playhead and stream stay where the file left them.
    if let Some(held) = pin_index::at(path, frame).or_else(|| pin_scrub::at(path, frame)) {
        media.shown_for_the_hand = Some(held);
        return true;
    }

    // Nearest is taken over every run this pin holds (media + index + scrub), not just the media
    // run: a box change restarts the index walk at the new size (`pin_install.rs::take_pin_relayout`
    // -> `pin_index::start`), and while it fills, the older runs hold a closer frame than the media
    // alone. Own-run ties win (`<=`) because an own frame is a playhead move.
    let own = media
        .nearest_frame_to(frame)
        .map(|(at, held)| (at, held, true));
    let borrowed = pin_index::nearest(path, frame)
        .into_iter()
        .chain(pin_scrub::nearest(path, frame))
        .min_by_key(|(at, _)| at.abs_diff(frame))
        .map(|(at, held)| (at, held, false));
    let nearest = match (own, borrowed) {
        (Some(own), Some(borrowed)) => {
            if own.0.abs_diff(frame) <= borrowed.0.abs_diff(frame) {
                Some(own)
            } else {
                Some(borrowed)
            }
        }
        (own, borrowed) => own.or(borrowed),
    };

    let Some((at, held, of_the_run)) = nearest else {
        return false;
    };

    // Nearest frame of the media's own run: move the playhead there and drop any borrowed frame;
    // a borrowed index/scrub frame is only painted beside the media (playhead unchanged).
    if of_the_run {
        media.show_the_frame(at);
        media.shown_for_the_hand = None;
    } else {
        media.shown_for_the_hand = Some(held);
    }

    at == frame
}

/// Take the pinned picture to `frame` via `show_the_frame_of_the_file`, ignoring its exactness
/// answer (media run / `pin_index` / `pin_scrub` / nearest). Caller:
/// `pin_input.rs::pinned_transport_press` (animated track press).
///
/// CONTRACT: no decode is requested. The media's run is the picture; frames past the decoded ones
/// arrive through its stream, so the media is never replaced for a place under a hand.
pub(super) fn take_the_picture_to_frame(frame: usize) {
    let _ = show_the_frame_of_the_file(frame);
}

/// Let go of a played picture after a track drag or click: drop `shown_for_the_hand` and put the
/// media's playhead on the frame the hand left (`frame`, a file index).
///
/// CONTRACT: drops the borrowed frame first; if `current_frame_of_file() == Some(frame)` stops;
/// else moves to `media.nearest_frame_to(frame)` (`MediaData::show_the_frame`), one frame of the
/// media's own run (index/scrub frames are not installed). An empty run is left as-is. No decode
/// and no media replacement. Callers: `pin_input.rs::pinned_transport_release` (animated scrub
/// end) and `pin_drag.rs::pin_capture_lost`.
pub(super) fn settle_the_picture_on(frame: usize) {
    let Ok(mut media) = CURRENT_MEDIA.lock() else {
        return;
    };
    let Some(media) = media.as_mut() else {
        return;
    };

    media.shown_for_the_hand = None;

    if media.current_frame_of_file() == Some(frame) {
        return;
    }

    // WHY nearest frame of the run even while the stream still fills: `keep_animation_place`
    // merges the pre-box-change run with the new box's frames (`merge_the_run`), so the run keeps
    // the file's places; leaving the playhead untouched on a not-fully-loaded run made a release
    // after resize seek nowhere (picture played on from wherever the resize put it).
    if let Some((at, _)) = media.nearest_frame_to(frame) {
        media.show_the_frame(at);
    }
}
