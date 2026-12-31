//! Pinned player retirement and pass-end handling: parks the outgoing player until its replacement
//! arrives (or dies/times out), reaps orphaned kills, and answers pinned film pass ends for
//! FFmpeg/mpv players (`loop_ended_pinned_player`) and the media engine (`answer_native_pass_end`).

use super::pin_trace::note_pin_trace;
use super::*;
use crate::formats::routing::NavCategory;

/// An outgoing player parked while its replacement launches: `(retiring, replacement, started)`.
///
/// ORDER: the outgoing player is not ended before its replacement stands: ending it first leaves a
/// band with nothing in it for the new player's open+seek time (a desktop flash through the pin on
/// a slow HEVC film). It is parked here and ended by `settle_video_retirement` once the replacement
/// arrives (`pin_film_host::the_players_window_is_up`), dies, or
/// `video_playback::VIDEO_START_WAIT_SECS` elapses.
/// The shipped `FreezeRoad::Dc` road instead captures the outgoing picture, paints it as a host
/// cover and requests the player's end at once (`pin_playback::relaunch_pinned_player` ->
/// `pin_film_thumbnail::stand_the_outgoing_picture_from_its_dc` -> `stand_the_still`), so the
/// replacement starts behind a still of this app's own, not behind a live player (a rejected
/// capture falls back to the `Off` road, which parks); a hover take-up freezes the hover player
/// instead
/// (`pin_playback::freeze_the_outgoing_picture`, bounded by `pin_film_host::settle_pin_handover`).
///
/// INVARIANT: at most one player parked (one slot, not a list). A relaunch arriving while one is
/// parked is resolved by `retirement_after_relaunch`: if the newly retired player is the picture on
/// screen it displaces the parked one (which is ended at once); otherwise the parked one stays as
/// the picture and the in-between player is ended.
///
/// WHY not let two live players overlap: the parked player is a whole process that keeps playing
/// sound over its replacement, and its window cannot be addressed reliably —
/// `ffplay_window::video_window_for` reads the one published `VIDEO_HWND` (pid-checked) or the
/// hosted source window, so a pause key posted to the parked player can miss and `PostMessageW`
/// only queues (delivery unconfirmed; see `pin_model::transport_playing`).
#[derive(Clone, Copy)]
pub(super) struct VideoRetirement {
    /// Outgoing player pid. `ffplay_window::terminate_player_pid` ends it only while it still
    /// matches the image noted for the pid (`video_process_image_for`); an old pid may be reused.
    pub(super) retiring: u32,
    /// Replacement player pid; its arrival (`pin_film_host::the_players_window_is_up`), death, or
    /// the start bound ends the parked wait.
    pub(super) replacement: u32,
    /// When the replacement was begun. UNIT: `Instant`; `retire_ready` bounds the wait by
    /// `video_playback::VIDEO_START_WAIT_SECS` (same bound as `video_playback::player_wait`), so a
    /// player that never opens a window does not leave the retired one playing forever.
    pub(super) started: Instant,
}

/// Parked outgoing player of the current relaunch, or `None`.
///
/// Global (not in `CURRENT_MEDIA`) so the question can be answered with no media/pin up: the loop
/// tick settles it (`settle_video_retirement`), any thread may ask `a_player_is_parked`, and pin
/// end drains it (`settle_the_retirement_for_a_pin_that_is_going`).
pub(super) static VIDEO_RETIREMENT: Lazy<Mutex<Option<VideoRetirement>>> =
    Lazy::new(|| Mutex::new(None));

/// Whether a replaced player is parked awaiting its replacement (feeds
/// `ffplay_window::refresh_a_player_may_be_running` / seam `A_PLAYER_MAY_BE_RUNNING`).
pub(super) fn a_player_is_parked() -> bool {
    match VIDEO_RETIREMENT.try_lock() {
        Ok(held) => held.is_some(),
        // Contention (retirement in flight) or poison (not read as no player): treat as parked.
        Err(_) => true,
    }
}

/// Park the outgoing player of a relaunch until the replacement arrives
/// (`settle_video_retirement`).
///
/// CONTRACT: no-op (no refresh) when `retiring == 0`, `replacement == 0`, or
/// `retiring == replacement`; otherwise refreshes `A_PLAYER_MAY_BE_RUNNING` after dropping the lock
/// (also no-op on a poisoned lock). Callers:
/// `pin_playback::relaunch_pinned_player` and `pin_install::swap_pinned_media` (a step keeping the
/// outgoing picture).
///
/// INVARIANT: `VIDEO_RETIREMENT` is locked across `retirement_after_relaunch`, any immediate
/// `end_retired_player` and the write-back; releasing it and re-locking would let a relaunch on
/// another thread park a player the put-back then overwrites (orphan player).
pub(super) fn retire_replaced_player(retiring: u32, replacement: u32) {
    if retiring == 0 || replacement == 0 || retiring == replacement {
        return;
    }

    let Ok(mut held) = VIDEO_RETIREMENT.lock() else {
        return;
    };

    let (parked, ending) = retirement_after_relaunch(
        *held,
        retiring,
        replacement,
        // `retiring_up`: the newly retired player is the picture on screen. Hosted films answer
        // through the registration source (`pin_film_thumbnail::the_source_is_standing`), not a
        // top-level window: a source whose window is up but has not been handed the picture over
        // covers nothing — the player it displaced is still on screen.
        video_window_for(retiring).is_some()
            || pin_film_thumbnail::the_source_is_standing(retiring),
        Instant::now(),
    );
    if let Some(ending) = ending {
        // Same bookkeeping as a settled retirement: the player has left the media and `VIDEO_PID`
        // already names its replacement, so nothing else will end it or stop holding it
        // (`end_retired_player`).
        note_the_retirement(end_retired_player(ending), ending);
    }
    *held = parked;
    drop(held);
    refresh_a_player_may_be_running();
}

/// Drop a parked retirement whose outgoing player a cover already ended at once, clearing the slot
/// only when `pending.retiring == pid`; always refreshes `A_PLAYER_MAY_BE_RUNNING`.
///
/// Caller: `pin_film_thumbnail::stand_the_still` (after `retire_orphaned_player(pid)`).
pub(super) fn forget_the_retirement_of(pid: u32) {
    if let Ok(mut held) = VIDEO_RETIREMENT.lock() {
        if held.is_some_and(|pending| pending.retiring == pid) {
            *held = None;
        }
    }
    refresh_a_player_may_be_running();
}

/// Trace `player retired after the swap pid {pid}` when `end == RetireEnd::Gone` (the last step of
/// a relaunch: trace order reads swap then retirement).
fn note_the_retirement(end: RetireEnd, pid: u32) {
    if end == RetireEnd::Gone {
        note_pin_trace!("player retired after the swap pid {pid}");
    }
}

/// Trace a player ended while it is still the picture or while it holds the foreground: lines that
/// must never appear in a correct run.
///
/// INVARIANT: no player is ended while its source is still the host registration's picture
/// (`pin_film_thumbnail::the_source_is_standing(pid)` -> `the picture went with it`). A still road
/// unregisters before ending (`pin_film_thumbnail::stand_the_still`); a relaunch parks the player
/// until its replacement stands (`retire_replaced_player`).
///
/// GOTCHA: ending a player that holds the foreground (`GetForegroundWindow() ==
/// ffplay_window::video_window_for(pid)` -> `it held the foreground`) leaves the front on a window
/// this app has just hidden: no visible window active, Explorer caption/Chromium UI does not
/// repaint until clicked (`pin_lifecycle::give_the_foreground_back_from`).
///
/// The front is compared with `ffplay_window::video_window_for(pid)` (pid-checked `VIDEO_HWND` or
/// the hosted source window), never with any window a process id happens to own: a test player can
/// share its id with windows the test put up. `pid == 0` is ignored.
pub(super) fn note_an_end_while_standing(pid: u32) {
    if pid == 0 {
        return;
    }
    if pin_film_thumbnail::the_source_is_standing(pid) {
        note_pin_trace!("player ended while standing pid {pid}: the picture went with it");
    }
    // SAFETY: reads the desktop foreground window; no handle precondition.
    let front = unsafe { GetForegroundWindow() };
    if !front.is_invalid() && ffplay_window::video_window_for(pid) == Some(front) {
        note_pin_trace!("player ended while standing pid {pid}: it held the foreground");
    }
}

/// Resolve a relaunch arriving while another player may be parked: returns `(new slot, pid to end
/// now)`.
///
/// CONTRACT: `previous == None` -> park `(retiring, replacement, now)`, end nothing. Same
/// `retiring` pid parked again -> keep `previous.started`, update `replacement`, end nothing (the
/// player stays the picture it was parked for). Otherwise `retiring_up == true` -> the retiring
/// player is the picture on screen and displaces the parked one: park `(retiring, replacement,
/// previous.started)`, end `previous.retiring`. `retiring_up == false` -> the parked player is
/// still the only picture: park `(previous.retiring, replacement, previous.started)`, end
/// `retiring`.
///
/// WHY one slot: a second wait would stack on a player nothing will look at again; the in-between
/// player has no picture to lose when `retiring_up` is false. `started` always stays the oldest
/// player's: re-basing on `now` would let the wait outlive the first start by arbitrarily many
/// relaunches.
pub(super) fn retirement_after_relaunch(
    previous: Option<VideoRetirement>,
    retiring: u32,
    replacement: u32,
    retiring_up: bool,
    now: Instant,
) -> (Option<VideoRetirement>, Option<u32>) {
    let Some(previous) = previous else {
        return (
            Some(VideoRetirement {
                retiring,
                replacement,
                started: now,
            }),
            None,
        );
    };

    // Same `retiring` pid parked again: keep the original `started`, advance `replacement`, end
    // nothing — the parked player is still the picture it was parked for.
    if previous.retiring == retiring {
        return (
            Some(VideoRetirement {
                retiring,
                replacement,
                started: previous.started,
            }),
            None,
        );
    }

    if retiring_up {
        return (
            Some(VideoRetirement {
                retiring,
                replacement,
                started: previous.started,
            }),
            Some(previous.retiring),
        );
    }

    (
        Some(VideoRetirement {
            retiring: previous.retiring,
            replacement,
            started: previous.started,
        }),
        Some(retiring),
    )
}

/// True when the parked outgoing player may be ended now: the replacement is up, the replacement
/// is gone, or `waited` reached `video_playback::VIDEO_START_WAIT_SECS` (the same bound
/// `video_playback::player_wait` gives a first start).
///
/// WHY: ending the only picture there is leaves an empty band; keeping it after the replacement
/// died or timed out leaves the old player over a file nothing will show.
pub(super) fn retire_ready(
    replacement_up: bool,
    replacement_alive: bool,
    waited: Duration,
) -> bool {
    replacement_up || !replacement_alive || waited >= Duration::from_secs(VIDEO_START_WAIT_SECS)
}

/// Outcome of asking a retired player to end.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum RetireEnd {
    /// Confirmed gone; the caller drops its record/pid and stops waiting.
    Gone,
    /// Still there after the request; the caller keeps the pid parked and retries.
    Asked,
}

/// Map whether the retired player was still alive after the end request: alive -> `Asked`, dead ->
/// `Gone`.
///
/// Same terminate-then-recheck rule as `ffplay_window::kill_stray_video_process`: termination is a
/// request (`ffplay_window::terminate_player_pid`); only `ffplay_window::is_player_pid_alive`
/// (image-checked) says gone. A retired player's `Child` handle is gone by now (the media dropped
/// it or `pin_playback::relaunch_pinned_player` cleared `video_process`), and `VIDEO_PID` now names
/// the replacement, so nothing else in the preview will ever ask again.
pub(super) fn retire_end(alive: bool) -> RetireEnd {
    if alive {
        RetireEnd::Asked
    } else {
        RetireEnd::Gone
    }
}

/// Ask a retired player to end, answering `Gone`/`Asked`; on `Gone` forgets its
/// `engine_processes` record.
///
/// CONTRACT: always calls `ffplay_window::terminate_player_pid(pid)`; forgets the engine-process
/// record only when `retire_end(ffplay_window::is_player_pid_alive(pid)) == Gone`. `record_player`
/// persists every player for the next run (`src/app/engine_processes.rs::record_player` / `forget`),
/// and neither
/// `ffplay_window::is_video_process_running` (reads the `CURRENT_MEDIA` handle) nor
/// `ffplay_window::kill_stray_video_process` (reads `VIDEO_PID`) will ever name this player again —
/// both already name the replacement. Without this forget, each seek/subtitle/level/pass-end
/// relaunch leaks a dead pid in the state file until run end.
pub(super) fn end_retired_player(pid: u32) -> RetireEnd {
    terminate_player_pid(pid);
    let end = retire_end(is_player_pid_alive(pid));
    if end == RetireEnd::Gone {
        // Confirmed gone: drop the record so the next run's `reap_leftovers` does not chase a dead
        // pid.
        engine_processes::forget(pid);
    }
    end
}

/// Terminate a player superseded before it could publish (kill-on-supersede); returns true when
/// nothing is left (pid 0 or confirmed gone).
///
/// WHY: a relaunch stranded by a newer gesture must never be shown or placed at a stale box; kill
/// it while the cover is up. On confirmed gone: `engine_processes::forget(pid)` then
/// `ffplay_window::clear_video_process_state(pid)` (clears `VIDEO_PID` only while it still names
/// `pid`), so no
/// show path finds it and no audio survives. Unconfirmed -> false; caller keeps
/// `pin_playback::PIN_PENDING_RELAUNCH` and retries on the next
/// `pin_playback::reap_superseded_relaunch` (relaunch, `show_current_replacement`,
/// `revalidate_shown_replacement`, `pin_playback::reconcile_swap_take_up`, pin end — not a per-tick
/// settle).
/// Termination is a request, not a wait (`ffplay_window::terminate_player_pid`).
pub(super) fn kill_superseded_player(pid: u32) -> bool {
    if pid == 0 {
        return true;
    }

    terminate_player_pid(pid);

    if is_player_pid_alive(pid) {
        return false;
    }

    // Confirmed gone: drop the engine-process record (same bookkeeping as `end_retired_player`)
    // before clearing the rest of the player state.
    engine_processes::forget(pid);
    clear_video_process_state(pid);
    true
}

/// Pids of players a teardown or cover asked to end whose kill is not yet confirmed.
///
/// WHY: termination is a request (`ffplay_window::terminate_player_pid`) and a teardown cannot
/// wait; the pending record that would retry it is cleared on pin end
/// (`pin_playback::PIN_PENDING_RELAUNCH`, `VIDEO_RETIREMENT`), and dropping the pid would leave an
/// orphan ffplay with sound. Parked here instead, owned by no pin, and retried every tick by
/// `settle_orphaned_video_kills` via `settle_video_retirement` (runs regardless of pin state).
pub(super) static ORPHANED_VIDEO_KILLS: Lazy<Mutex<Vec<u32>>> =
    Lazy::new(|| Mutex::new(Vec::new()));

/// End a player nothing waits on: confirmed gone -> `ffplay_window::clear_video_process_state(pid)`
/// and return;
/// still alive -> park `pid` (deduped) in `ORPHANED_VIDEO_KILLS` for the loop tick to retry.
///
/// `pid == 0` is ignored. Also the relaunch road that ends the player a `FreezeRoad::Dc` still
/// replaced (`pin_playback::relaunch_pinned_player`): nothing waits on it, so it is killed at once
/// rather than parked in `VIDEO_RETIREMENT`; an unconfirmed kill goes to the orphan list.
pub(super) fn retire_orphaned_player(pid: u32) {
    if pid == 0 {
        return;
    }
    if end_retired_player(pid) == RetireEnd::Gone {
        clear_video_process_state(pid);
        return;
    }
    if let Ok(mut held) = ORPHANED_VIDEO_KILLS.lock() {
        if !held.contains(&pid) {
            held.push(pid);
        }
    }
}

/// Take the parked retirement (if any) at pin end and end its player through
/// `retire_orphaned_player` (unconfirmed kill -> orphan reaper); always refreshes
/// `A_PLAYER_MAY_BE_RUNNING`.
///
/// WHY at close: the parked player is kept on screen for the pin's window; once the pin is going
/// nothing will hand over to it, and waiting a tick would leave a whole player on the desktop in
/// the meantime (`settle_video_retirement` would also end it next tick via `!pinned()`). Caller:
/// `pin_lifecycle::end_pin_beside_the_state` (loop tick and watchdog roads).
pub(super) fn settle_the_retirement_for_a_pin_that_is_going() {
    let parked = VIDEO_RETIREMENT
        .lock()
        .ok()
        .and_then(|mut held| held.take());
    if let Some(parked) = parked {
        retire_orphaned_player(parked.retiring);
    }
    refresh_a_player_may_be_running();
}

/// Retry every orphaned kill via `end_retired_player`, retaining only pids not yet confirmed gone;
/// a confirmed-gone pid additionally gets `ffplay_window::clear_video_process_state(pid)` before
/// removal.
fn settle_orphaned_video_kills() {
    let Ok(mut held) = ORPHANED_VIDEO_KILLS.lock() else {
        return;
    };
    held.retain(|&pid| {
        if end_retired_player(pid) != RetireEnd::Gone {
            return true;
        }
        // Confirmed gone: clear `VIDEO_PID`/`VIDEO_HWND` where the pid still names it, then drop
        // it from the list.
        clear_video_process_state(pid);
        false
    });
}

#[cfg(test)]
pub(super) fn orphaned_video_kills() -> Vec<u32> {
    ORPHANED_VIDEO_KILLS
        .lock()
        .map(|held| held.clone())
        .unwrap_or_default()
}

#[cfg(test)]
pub(super) fn orphaned_video_kills_push_for_test(pid: u32) {
    if let Ok(mut held) = ORPHANED_VIDEO_KILLS.lock() {
        if !held.contains(&pid) {
            held.push(pid);
        }
    }
}

/// Loop-tick settle: retries orphaned kills, then ends the parked outgoing player once its
/// replacement arrived or died, the start bound elapsed, or no pin is up.
///
/// CONTRACT: runs every tick whether pinned or not (`src/ui/preview_window/event_loop.rs` calls it
/// outside `if pinned()`); `settle_orphaned_video_kills` runs first. `VIDEO_RETIREMENT` is locked
/// for the read and write; on `RetireEnd::Asked` the slot stays and the end is re-asked on the
/// next tick that reaches the condition; on `Gone` the slot is cleared, `note_the_retirement`
/// traces, and `refresh_a_player_may_be_running` runs after unlock.
///
/// INVARIANT: lock held across the whole settle and record read under it, never taken out and put
/// back: a gap would let a relaunch on the pin window's thread park a player whose put-back then
/// overwrites it (orphan player alive on screen). Paths under the lock are short process/window
/// calls with no wait for exit, so a concurrent relaunch waits microseconds.
pub(super) fn settle_video_retirement() {
    // Orphan kills retry every tick regardless of pin state: teardown hands them here precisely
    // because no other settle retries them; must run even when `VIDEO_RETIREMENT` is empty.
    settle_orphaned_video_kills();

    let Ok(mut held) = VIDEO_RETIREMENT.lock() else {
        return;
    };
    let Some(pending) = *held else {
        return;
    };

    // Arrival is pid-specific: `ffplay_window::video_window_for` checks the published `VIDEO_HWND`'s
    // owner pid or returns the hosted source window, and
    // `pin_film_host::the_players_window_is_up` adds `the_hosted_player_is_drawing`. Do not ask "is
    // any window up": the outgoing player's window is on screen throughout, and the monitor may have
    // published `VIDEO_HWND` for either player.
    let arrival = pin_film_host::the_players_window_is_up(pending.replacement);

    // GOTCHA: while `pin_film_thumbnail::a_handover_is_pending_for(replacement)` holds, the host
    // still draws the outgoing player's source; ending it on the start timeout would show the black
    // frame the handover exists to keep out. The handover has its own `VIDEO_START_WAIT_SECS` bound
    // and swaps anyway at it (`pin_film_thumbnail::hand_the_picture_over`), so only a dead
    // replacement ends this wait here.
    let handing_over = pin_film_thumbnail::a_handover_is_pending_for(pending.replacement);
    let ended = if handing_over {
        // A replacement that died has no swap left to wait for and nothing holding the picture up.
        !is_player_pid_alive(pending.replacement)
    } else {
        retire_ready(
            arrival,
            is_player_pid_alive(pending.replacement),
            pending.started.elapsed(),
        )
    };

    // `!pinned()` ends the wait at once: the pin window this player was kept for is gone (closed,
    // walked off, hover took over), so no arrival will be answered; waiting the full
    // `VIDEO_START_WAIT_SECS` would leave the old player on the desktop ten seconds after the pin.
    let mut settled = false;
    if !pinned() || ended {
        // Unconfirmed end (`RetireEnd::Asked`): keep the slot and retry next tick — nothing else
        // will ever ask this pid again (`end_retired_player`); the wait is over either way.
        if end_retired_player(pending.retiring) == RetireEnd::Gone {
            note_the_retirement(RetireEnd::Gone, pending.retiring);
            *held = None;
            settled = true;
        }
    }
    drop(held);
    if settled {
        refresh_a_player_may_be_running();
    }
}

/// Reconcile the pinned transport bar against the actual player: if the player process has gone,
/// write `PinTransport::player_gone(played)` so the bar stops claiming playback.
///
/// CONTRACT: only `pin_geometry::current_media_type() == Some(MediaType::Video)` and `pinned()`;
/// no-op while `ffplay_window::is_video_process_running()`; reads
/// `pin_playback::pin_playhead(&pin.transport).or(pin.transport.paused_at)` under
/// `pin_window::pin_state()` (no-op when `None`), then writes via
/// `pin_playback::update_pin_transport`.
///
/// WHY: every bar claim is an assertion from launch or key input, never a player reading; a player
/// that exited (film end, taskbar close, external kill) leaves stale claims. `player_gone` sets
/// `paused_at = Some(at)` and clears `started`/`pending_hold`/`seeking`, so the pause glyph cannot
/// stick and the next press resumes from that second.
///
/// ORDER: read under `pin_window::pin_state()` and drop the guard before
/// `pin_playback::update_pin_transport` re-locks `PIN_STATE` (non-reentrant; same rule as
/// `pin_lifecycle::pin_media_is_alive` dropping `CURRENT_MEDIA`).
pub(super) fn settle_pinned_transport() {
    if current_media_type() != Some(MediaType::Video) || !pinned() {
        return;
    }

    if is_video_process_running() {
        return;
    }

    // Read in one look and drop the `PIN_STATE` guard before `update_pin_transport` re-locks
    // `PIN_STATE` (non-reentrant; same self-deadlock rule as `pin_lifecycle::pin_media_is_alive`).
    let played = {
        let Some(pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin() else {
            return;
        };
        pin_playhead(&pin.transport).or(pin.transport.paused_at)
    };
    let Some(played) = played else {
        // Nothing was ever claimed and nothing is running: a bar with nothing behind it, which is
        // the state a pin that is only just starting is in and is not a reconciliation to make.
        return;
    };

    update_pin_transport(|transport| transport.player_gone(played));
}

/// Grace before a gone player's exit reads as the film having finished rather than a kill.
/// UNIT: seconds (`5.0`).
///
/// WHY: `PinTransport::started` is a wall clock from launch while playback can lag it by seconds on
/// a heavy film (`-framedrop` drops frames rather than waiting: a 2560x1440 144 fps HEVC file on a
/// machine that cannot decode it real time). An exact comparison would restart early (cutting the
/// last scene) or never detect the end. Deliberately lopsided: restarting up to 5 s early costs one
/// loop's tail; never restarting leaves a frozen pin; closing the player in the last 5 s reads as
/// finished (begins again under `Loop`; indistinguishable from asking for it).
pub(super) const FILM_END_GRACE_SECONDS: f64 = 5.0;

/// Meaning of a pinned video player being gone, derived only from this app's clock and the known
/// duration (`transport.duration`; the player cannot be asked).
///
/// WHY the loop is the app's: `-loop 0` is omitted on seek launches because `-ss` makes ffplay loop
/// back to the seek point, not the film start (measured FFmpeg 9.0.2: an 8 s clip at `-ss 6` wraps
/// at 5.208 s; `video_launch::loop_is_ours`). So the player plays once and the app relaunches it;
/// the only question at each pass end is finished vs killed.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PlayerEnd {
    /// The film was watched to its end and is to be begun again from the top.
    Finished,
    /// The player is gone for some other reason, and the film holds where it stopped.
    Gone,
}

/// Whether a gone player ended because its film did: `Finished` iff `playing && !retiring` and
/// `duration > 0` with `reached >= duration - FILM_END_GRACE_SECONDS`; else `Gone`.
///
/// CONTRACT: `reached` is app-clock seconds since the player began, not wrapped at duration
/// (`transport_clock` wraps only for the drawn playhead; end detection must see past the wrap).
/// `playing == false` covers a held film whose player was killed; `retiring` covers a player this
/// app asked to end; `duration` `None`/non-positive is unreadable, never finished.
pub(super) fn player_end(
    playing: bool,
    reached: f64,
    duration: Option<f64>,
    retiring: bool,
) -> PlayerEnd {
    let long_enough = duration
        .filter(|duration| *duration > 0.0)
        .is_some_and(|duration| reached >= duration - FILM_END_GRACE_SECONDS);

    if playing && !retiring && long_enough {
        PlayerEnd::Finished
    } else {
        PlayerEnd::Gone
    }
}

/// Whether a still-running pass reached its file's end on the app clock: `duration > 0` and
/// `reached >= duration` (no grace).
///
/// For a player that stays up at EOF — mpv with `--keep-open=yes --keep-open-pause=no`
/// (`video_playback::start_mpv_video_playback`); the `FILM_END_GRACE_SECONDS` slack belongs only
/// to reading a gone player's exit as finished. Cutting 5 s off the tail here would start the next
/// file while the current one is still talking.
pub(super) fn pass_ended(reached: f64, duration: Option<f64>) -> bool {
    duration
        .filter(|duration| *duration > 0.0)
        .is_some_and(|duration| reached >= duration)
}

/// Answer the end of a pinned film's pass: stop/hold it, step the walk on, or begin it again from
/// the top. Returns whether this tick acted.
///
/// Called first in a pinned tick (`src/ui/preview_window/event_loop.rs`, before
/// `pin_lifecycle::pin_media_failed_before_a_frame`, `pin_lifecycle::pin_media_is_alive` and
/// `settle_pinned_transport`; the caller skips it while
/// `pin_playback::a_relaunch_is_in_flight()`). ORDER is load-bearing: an exited player looks the
/// same to those readers as a killed one, so answering after them would restart or close a pin
/// that was already handled.
///
/// Covers `MediaType::Video` only:
/// - live player (mpv stands on its last frame; a `-loop 0` ffplay keeps running): `pass_ended`
///   off the app clock, no grace; `Loop` is left to `video_hw::video_loop_tick`'s wrap, `Continue`
///   asks the walk, `Pause` holds.
/// - gone player (e.g. ffplay exited): `player_end` with `FILM_END_GRACE_SECONDS` and the
///   retirement flag; `Loop`/`Continue` per `video_playback::current_pin_mode_video_end_of_file`.
///
/// `Pause`: on `Ffplay` with `video_launch::rewind_due` true, restart at
/// `video_launch::rewind_launch_seconds()` held (`RestartReason::End`) so the new player lands with
/// `pending_hold`; otherwise a live Ffplay player is held by `ffplay_window::video_key_pause` (or
/// ended via `pin_playback::hold_pinned_player_without_a_key` when no window can take the key); an
/// mpv player covered by `video_playback::pin_video_pauses_at_the_top` + `rewind_due` returns
/// false so `video_hw::video_loop_tick` (later in the tick) seeks to top and pauses over the pipe;
/// an mpv film the rewind cannot take home is written `player_gone(held)`.
///
/// XREF: `pin_walk::ask_pin_walk`, `pin_model::PinTransport::player_gone`.
pub(super) fn loop_ended_pinned_player(
    anchor: Option<NavCategory>,
    wait: &mut Option<PinWait>,
    busy: bool,
) -> bool {
    // An advance already on its way is not asked for again: the clock underneath keeps
    // counting past the end while the walk is out, so without this every tick would ask
    // another walk and the pin would step once per answer rather than once per end.
    if busy {
        return false;
    }

    if current_media_type() != Some(MediaType::Video) {
        return false;
    }

    let Some((path, content, transport, _)) = pinned_playback_state() else {
        return false;
    };
    if transport.pending_hold {
        return false;
    }

    let Some(started) = transport.started else {
        // Nothing was ever running, so nothing ended: this is a bar with nothing behind it and it
        // is `settle_pinned_transport`'s to answer, not this one's.
        return false;
    };

    // End-of-file mode read at answer time (`video_playback::current_pin_mode_video_end_of_file`):
    // `Pause` holds at the top, `Loop` replays, `Continue` asks the walk for the next file (folder
    // order, or shuffled when the pin's shuffle is on; `pin_walk::ask_pin_walk`).
    let end_of_file = current_pin_mode_video_end_of_file();

    // A held film is not at its pass end even if `started`+elapsed has passed duration: the clock
    // is not rebased on a hold (`pin_model::PinTransport::held` keeps `started`), so a long hold
    // would otherwise read as finished under the hand; `released` rebases on resume.
    if transport.paused_at.is_some() {
        return false;
    }

    let retiring = VIDEO_RETIREMENT
        .lock()
        .is_ok_and(|pending| pending.is_some());
    let reached = started.1 + started.0.elapsed().as_secs_f64();

    // A live player (mpv stands on its last frame) is judged by the film's own end (`pass_ended`,
    // no grace); a gone player by `player_end` with the grace and the retirement flag. Any parked
    // retirement is for another pid: a live replacement's clock was begun at its own start second
    // (`pin_playback::restart_pinned_player`), so `retiring` does not apply to it.
    let live = is_video_process_running();
    let ended = if live {
        pass_ended(reached, transport.duration)
    } else {
        player_end(true, reached, transport.duration, retiring) == PlayerEnd::Finished
    };
    if !ended {
        return false;
    }

    // ORDER: `Pause` on `VideoRoute::Ffplay` due for rewind (`video_launch::rewind_due`, 0.1 s
    // early while the film still plays — `video_launch::REWIND_MARGIN_SECS`) restarts at the top
    // held (`RestartReason::End`; `pending_hold` is delivered by `settle_pending_hold` on the
    // window-up tick). Ffplay has no key that seeks to zero (`video_launch::rewind_launch_seconds`),
    // and left to run out it closes its own window: an empty band and a press with nothing to play.
    if end_of_file == PinEndOfFile::Pause
        && video_route(&path) == VideoRoute::Ffplay
        && video_launch::rewind_due(true, transport.duration, reached)
    {
        restart_pinned_player(
            &path,
            content,
            video_launch::rewind_launch_seconds(),
            true,
            RestartReason::End,
        );
        return true;
    }

    // Where `video_playback::pin_video_pauses_at_the_top` holds (mpv + `Pause` + `rewind_due`), the
    // tick's later `video_hw::video_loop_tick` owns the rewind: it seeks the pipe to the top and
    // pauses, so the play press is a plain `set_paused(false)` with no seek against a player stopped
    // at EOF (which would restart mpv's whole chain and drop the picture). Returning false here lets
    // it; writing the film down as held here would make `video_hw::video_loop_action` return `Held`
    // (`!playing`) and skip the rewind.
    //
    // A film the rewind cannot take home — duration unread (`None`) or <= `REWIND_MARGIN_SECS`
    // (0.1 s) — falls through to the hold arm below, the bar's only answer for a player standing
    // on its last frame.
    if pin_video_pauses_at_the_top(&path)
        && video_launch::rewind_due(true, transport.duration, reached)
    {
        return false;
    }

    if end_of_file == PinEndOfFile::Pause {
        // Live player whose end of file is `Pause` and which the rewind cannot take home: settle
        // the bar here (`settle_pinned_transport` only reconciles a gone player; a standing mpv
        // would leave the clock sweeping past the end and the button claiming playback). `held`
        // clamps to the film's end when known: `duration.unwrap_or(reached).min(reached)`.
        if !live {
            // A player that has gone is the reconcile's to answer, and it writes the second the
            // *wrapped* clock stands at — which is where the bar and the next press expect it.
            return false;
        }
        let held = transport.duration.unwrap_or(reached).min(reached);
        // `VideoRoute::Ffplay` live at pass end: the pin may be running the hover's adopted player
        // (`pin_playback::begin_the_adopted_film_in_the_host`), still carrying the `-loop 0` it was
        // launched with when `video_loop` was on (the pin begins no player over one already going),
        // so it wraps itself at every pass end. ffplay has no command channel: the only stop is the
        // pause key (`ffplay_window::video_key_pause`); with no window to post it to, the player is
        // ended instead (`pin_playback::hold_pinned_player_without_a_key`).
        if video_route(&path) == VideoRoute::Ffplay {
            if video_key_pause() {
                update_pin_transport(|transport| transport.held(held));
            } else {
                hold_pinned_player_without_a_key(held);
            }
            return true;
        }
        update_pin_transport(|transport| transport.player_gone(held));
        return true;
    }

    if end_of_file != PinEndOfFile::Loop {
        // `Continue`: ask the walk for the next file (same ask as the caption's Next button),
        // setting `wait` only when `pin_walk::ask_pin_walk` queued it. A lingering player (mpv
        // standing on its last frame) is left for the swap the walk lands to take down.
        if ask_pin_walk(path.clone(), 1, anchor) {
            *wait = Some(PinWait::new());
        }
        // Hold the bar at the film's end (`player_gone(duration)` when known): the walk is a folder
        // read and the app clock would otherwise sweep past the end (wrapping the bar) while the
        // next file is looked up.
        if let Some(end) = transport.duration {
            update_pin_transport(|transport| transport.player_gone(end));
        }
        return true;
    }

    // `Loop` with the player still up (mpv standing on its last frame): return false and let
    // `video_hw::video_loop_tick` (later in the same tick, over the IPC pipe) do the wrap — the
    // `FILM_END_GRACE_SECONDS` slack belongs to reading a gone player, not to cutting the tail off
    // a live one. A gone player has no pipe left: relaunch at 0.0 here (`RestartReason::End`).
    if live {
        return false;
    }

    restart_pinned_player(&path, content, 0.0, false, RestartReason::End);
    true
}

/// Act on the media engine's pinned pass end (`pinned_native_video_end`): `Walk` stops the session
/// and asks `pin_walk::ask_pin_walk` for the next file (unconditionally sets
/// `*wait = Some(PinWait::new())`); `Hold` seeks to `video_launch::rewind_launch_seconds()` and
/// pauses, writing `PinTransport::held(top)`; `Nothing` does nothing.
///
/// Returns whether the end was acted on. `video_player::stop()` on `Walk` clears `playing_path`, so
/// `pinned_native_video_end` answers `Nothing` on the next tick. XREF:
/// `src/readers/video_player/playback.rs::{stop, seek, set_paused}`.
pub(super) fn answer_native_pass_end(
    end: NativePassEnd,
    path: &Path,
    anchor: Option<NavCategory>,
    wait: &mut Option<PinWait>,
) -> bool {
    match end {
        NativePassEnd::Nothing => false,
        NativePassEnd::Walk => {
            // `video_player::stop()` clears the session (so `pinned_native_video_end` returns
            // `Nothing` next tick), then asks the walk for the next file and arms the `PinWait`
            // (same ask/wait as the caption's Next button; set even if `ask_pin_walk` refused a
            // poisoned lock).
            video_player::stop();
            ask_pin_walk(path.to_path_buf(), 1, anchor);
            *wait = Some(PinWait::new());
            true
        }
        NativePassEnd::Hold => {
            // `Pause` at the top, engine route (no pipe): seek to
            // `video_launch::rewind_launch_seconds()` (0.0), pause, and write `held(0.0)`.
            // `pinned_native_video_end` only yields `Hold` inside
            // `video_launch::rewind_due`'s `REWIND_MARGIN_SECS` (0.1 s) window, so the seek lands
            // while the engine is still playing; the play press is then the plain
            // `set_paused(false)` resume (`pin_playback::toggle_pinned_playback`).
            let top = video_launch::rewind_launch_seconds();
            video_player::seek(top);
            video_player::set_paused(true);
            update_pin_transport(|transport| transport.held(top));
            true
        }
    }
}

/// What the media engine's pinned pass end asks of the pin.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum NativePassEnd {
    /// Not playing / not due home, or `Loop` (the engine loops itself via `SetLoop`, passed
    /// `video_playback::pin_video_loops(path)` in `video_player::play`).
    Nothing,
    /// The walk's next file; the ask the caption's Next button makes.
    Walk,
    /// The film taken back to its first frame and held there (`Pause` at its top).
    Hold,
}

/// Pure decision for the media engine's pinned pass end, from `(end_of_file, playing, due_home)`.
///
/// CONTRACT: `!playing || !due_home` -> `Nothing`; `Loop` -> `Nothing` (the engine loops itself:
/// `video_player::play` receives `video_playback::pin_video_loops(path)` as its `SetLoop` flag);
/// `Continue` -> `Walk`; `Pause` -> `Hold`. `due_home` is
/// `video_launch::rewind_due(true, duration, position)`, firing 0.1 s before the pass end.
///
/// Pure (no session) so it is testable without an engine; `pinned_native_video_end` reads the
/// thread-local session (`src/readers/video_player/playback.rs::SESSION`) into these three facts.
pub(super) fn native_pass_end(
    end_of_file: PinEndOfFile,
    playing: bool,
    due_home: bool,
) -> NativePassEnd {
    if !playing || !due_home {
        return NativePassEnd::Nothing;
    }

    match end_of_file {
        PinEndOfFile::Loop => NativePassEnd::Nothing,
        PinEndOfFile::Continue => NativePassEnd::Walk,
        PinEndOfFile::Pause => NativePassEnd::Hold,
    }
}

/// `native_pass_end` for the standing pin from live engine state; `Nothing` unless the pin shows
/// `path` and the engine is playing `path`.
///
/// CONTRACT: guards `pinned() && pinned_path() == Some(path)` and
/// `video_player::playing_path() == Some(path)`; then
/// `video_playback::current_pin_mode_video_end_of_file()`,
/// `pin_playback::pinned_playback_state()` (else `Nothing`),
/// `transport.paused_at.is_none() && video_player::is_playing()` (`playing`), and
/// `video_launch::rewind_due(true, video_player::duration(),
/// video_player::position().unwrap_or(0.0))` (`due_home`).
///
/// WHY the engine clock (`video_player::position`/`duration`), not `PinTransport::started`: the
/// engine session is single (one film at a time) and may already be part-way through when a pin
/// takes over a hover's session (`PinTransport::started` is `None` for NativeVideo; an app clock
/// would start at 0 at take-up).
pub(super) fn pinned_native_video_end(path: &Path) -> NativePassEnd {
    if !(pinned() && pinned_path().as_deref() == Some(path))
        || video_player::playing_path().as_deref() != Some(path)
    {
        return NativePassEnd::Nothing;
    }

    let Some((_, _, transport, _)) = pinned_playback_state() else {
        return NativePassEnd::Nothing;
    };

    native_pass_end(
        current_pin_mode_video_end_of_file(),
        // Held film (`paused_at.is_some()`) or dead/failed session is not playing: a hold is the
        // press's to release, and the engine position stands still while held.
        transport.paused_at.is_none() && video_player::is_playing(),
        video_launch::rewind_due(
            true,
            video_player::duration(),
            video_player::position().unwrap_or(0.0),
        ),
    )
}

/// Deliver a relaunch's owed hold once the new player's window is up: take the hold on the
/// player's own clock via `transport_clock` and clear `pending_hold` through
/// `pin_model::PinTransport::held`.
///
/// CONTRACT: only `MediaType::Video` + `pin_playback::pinned_playback_state()` +
/// `transport.pending_hold`; no-op until `ffplay_window::video_key_pause()` returns true (a window
/// exists). `at =
/// transport_clock(&transport).unwrap_or(0.0)` rebases the hold onto the running player's real
/// position (`pin_playback::transport_clock`), not the relaunch's start second.
///
/// WHY deferred: a relaunch begins the player before its window exists, and a hold is a posted
/// pause key (`ffplay_window::video_key_pause`); `PinTransport::begun(from, up=true, holding=true)`
/// sets `pending_hold` so the bar keeps a Play button over the paused film.
///
/// Pressing play while the hold is owed releases it without a key
/// (`pin_playback::toggle_pinned_playback`'s `pending_hold` arm -> `PinTransport::released`); a
/// dead player clears it with `PinTransport::player_gone`. If the player died without a window,
/// `settle_pinned_transport` writes it gone as held and the press relaunches from there
/// (`RestartReason::Engine`, or `RestartReason::End` at a finished film).
pub(super) fn settle_pending_hold() {
    if current_media_type() != Some(MediaType::Video) {
        return;
    }

    let Some((_, _, transport, _)) = pinned_playback_state() else {
        return;
    };
    if !transport.pending_hold {
        return;
    }

    // Wait for a window to post to: `ffplay_window::video_key_pause` returns false without one, and
    // posting into
    // nothing drops the key; the press would then fall back to beginning another player
    // (`pin_playback::toggle_pinned_playback`).
    if video_key_pause() {
        let at = transport_clock(&transport).unwrap_or(0.0);
        update_pin_transport(|state| state.held(at));
    }
}
