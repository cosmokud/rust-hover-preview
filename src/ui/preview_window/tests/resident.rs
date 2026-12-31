//! Hover-road resident mpv (`src/ui/preview_window/mpv_resident.rs`): what it is begun with, what a
//! served hover asks of it, what a hover ending does to it, and what its `MPV TTL` reaps.
//!
//! No real player is spawned here: `video_playback::spawn_player` notes one instead (test build),
//! and `mpv_resident::keep_a_resident_in_a_test` is thread-local and off by default, so one test's
//! resident can never serve another test's launch.

use super::*;
use crate::config::config::EngineIdle;

/// Test guard for the resident hover road: clears the mpv/pin trace logs and read stubs, sets
/// `pin_enabled`, forces mpv + `VideoEngine::Mpv`, and turns `keep_a_resident_in_a_test` on;
/// `Drop` turns the seam off (which ends the resident) and restores the stand-ins and `pin_enabled`.
struct ResidentStand {
    previous_pin_enabled: bool,
}

impl ResidentStand {
    fn new(pin_enabled: bool) -> Self {
        stand_pin(None);
        VIDEO_PID.store(0, Ordering::SeqCst);
        mpv_ipc::clear_noted();
        mpv_ipc::clear_reads();
        pin_trace::clear_noted();
        let previous_pin_enabled = CONFIG
            .lock()
            .map(|config| config.pin_enabled)
            .unwrap_or(true);
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_enabled = pin_enabled;
        }
        stand_mpv_in(Some(true));
        stand_ffplay_in(Some(false));
        stand_video_engine_in(Some((VideoEngine::Mpv, true)));
        mpv_resident::keep_a_resident_in_a_test(true);
        Self {
            previous_pin_enabled,
        }
    }
}

impl Drop for ResidentStand {
    fn drop(&mut self) {
        mpv_resident::keep_a_resident_in_a_test(false);
        stand_mpv_in(None);
        stand_ffplay_in(None);
        stand_video_engine_in(None);
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_enabled = self.previous_pin_enabled;
        }
        VIDEO_PID.store(0, Ordering::SeqCst);
        stand_pin(None);
    }
}

fn a_film() -> PathBuf {
    PathBuf::from("a-hovered-film.mkv")
}

/// Hover launch as the loop makes it: from 0.0 s, not held, at `volume`, parked off-display at
/// (-32000,-32000); no subtitle, no kind hint.
fn a_hover(path: &PathBuf, volume: u32) -> Option<PlayerProcess> {
    start_hover_video_playback(
        path, -32000, -32000, 320, 180, 0.0, false, volume, None, None,
    )
}

/// Starts a test resident via `mpv_resident::begin_a_resident_for_a_test(behind_the_host)` and
/// returns its pid; nothing is loaded and no read is answered — queue
/// `mpv_ipc::answer_a_read(pid, "video-params", ...)` before the hover to be served by it.
fn a_resident(behind_the_host: bool) -> u32 {
    mpv_resident::begin_a_resident_for_a_test(behind_the_host).expect("a noted resident")
}

/// `MediaData` for a hovered video with `player` attached as its process.
fn hover_media(player: PlayerProcess) -> MediaData {
    let mut media = create_loading_media(16, 16);
    media.media_type = MediaType::Video;
    media.video_process = Some(player);
    media
}

/// With no pin up `the_resident_may_serve(false)` is true and a hover is served by the standing
/// resident: `a_hover` returns that pid, `the_resident_pid` still names it, and no cold player is
/// spawned (no launch command noted).
#[test]
fn a_resident_serves_a_hover_when_no_pin_stands() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    assert!(
        mpv_resident::the_resident_may_serve(false),
        "a hover is served while no pin stands"
    );

    let pid = a_resident(true);
    mpv_ipc::clear_noted();
    mpv_ipc::answer_a_read(pid, "video-params", Some("{}"));
    let _ = take_last_spawned_command();

    let served = a_hover(&a_film(), 55).expect("the resident, serving this hover");

    assert_eq!(served.id(), pid, "the player is the resident that stood");
    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "and it is still the resident, holding the hover"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "no player was begun for this hover"
    );
}

/// A standing pin forbids the resident: `the_resident_may_serve(true)` is false, so
/// `mpv_resident::serve` returns `None` and the hover keeps its cold-player launch.
#[test]
fn a_resident_never_serves_while_a_pin_stands() {
    assert!(
        !mpv_resident::the_resident_may_serve(true),
        "a pin's film is never loaded on the hover's resident"
    );
}

/// `RHP_NO_RESIDENT` is read by presence only: `keeping_a_resident_from(None)` keeps the resident;
/// `Some(_)` of any value (including `""`, `"0"` and `"no-resident"`) keeps none — only an unset
/// variable restores the resident road.
/// XREF: `src/ui/preview_window/mpv_resident.rs::{NO_RESIDENT_VARIABLE, keeping_a_resident_from}`.
#[test]
fn the_no_resident_knob_is_read_by_presence_and_nothing_else() {
    assert_eq!(mpv_resident::NO_RESIDENT_VARIABLE, "RHP_NO_RESIDENT");
    let said = |value: Option<&str>| {
        mpv_resident::keeping_a_resident_from(value.map(std::ffi::OsStr::new))
    };

    assert!(
        said(None),
        "a run that says nothing is the resident road, byte for byte"
    );
    assert!(
        !said(Some("1")),
        "the variable being there is the run with no resident"
    );
    assert!(
        !said(Some("")),
        "and no value is read, so even an empty one is the switch"
    );
    assert!(
        !said(Some("0")),
        "nothing spells the resident road back on: unset is the only way back"
    );
    assert!(!said(Some("no-resident")));
}

/// With the resident seam off, `mpv_resident::serve` declines a hover before any spawn or pipe
/// write: returns `None`, begins no resident, notes no `mpv_ipc` line; the caller's own launch is
/// what begins the cold player.
#[test]
fn a_run_with_no_resident_kept_serves_no_hover() {
    let _room = the_room_to_itself();
    stand_pin(None);
    mpv_resident::keep_a_resident_in_a_test(false);
    mpv_ipc::clear_noted();
    let _ = take_last_spawned_command();

    let served = mpv_resident::serve(&a_film(), 55, false, (100, 100, 1400, 800));

    assert!(
        served.is_none(),
        "a hover the resident road does not answer is a player begun for it"
    );
    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "and no resident was begun for it either"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "nothing at all was begun: the launch's own fallback is what begins the player"
    );
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "and no line was offered down a pipe: {:?}",
        mpv_ipc::noted_lines()
    );
}

/// A served hover's mpv IPC lines carry: `loadfile` of the film with `replace`,
/// `set_property volume <hover level>`, and `set_property pause false` (play from the start, not
/// held where the last film was left).
#[test]
fn loadfile_asks_for_the_file_and_the_hover_volume() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    mpv_ipc::clear_noted();
    mpv_ipc::answer_a_read(pid, "video-params", Some("{}"));

    let _ = a_hover(&a_film(), 55).expect("the resident, serving this hover");

    let lines = mpv_ipc::noted_lines();
    assert!(
        lines
            .iter()
            .any(|line| line.contains(r#""command":["loadfile""#)
                && line.contains("a-hovered-film.mkv")
                && line.contains(r#""replace""#)),
        "the file is loaded on the player that is already there: {lines:?}"
    );
    assert!(
        lines
            .iter()
            .any(|line| line.contains(r#""command":["set_property","volume",55]"#)),
        "and the hover's own level is asked for it: {lines:?}"
    );
    assert!(
        lines
            .iter()
            .any(|line| line.contains(r#""command":["set_property","pause",false]"#)),
        "a hover's film plays from its beginning rather than held where the last one was: {lines:?}"
    );
}

/// A hover the resident cannot serve falls back to a cold player and costs the resident nothing:
/// with no `video-params` answer the offer fails, the resident is sent `stop` and left standby
/// (traces `hover loadfile failed` and `hover resident left warming`), `a_hover` returns a new pid,
/// and the resident stays recorded. `MPV TTL` still reaps it: `EngineIdle::Seconds(0)` + `tick`
/// drops it (`mpv resident let go (ttl)`), so a resident that can never serve is not kept for the
/// rest of the run.
#[test]
fn a_hover_that_cannot_be_served_falls_back_to_a_cold_player() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    let _ = take_last_spawned_command();

    let cold = a_hover(&a_film(), 55).expect("a player of the hover's own");

    assert_ne!(
        cold.id(),
        pid,
        "a player begun for the hover, not the resident"
    );
    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "and the resident that could not serve it is kept rather than killed for it"
    );
    assert!(
        take_last_spawned_command().is_some(),
        "the cold player is the launch the hover road had before the resident"
    );
    let traced = pin_trace::noted_lines();
    assert!(
        traced
            .iter()
            .any(|line| line.contains("hover loadfile failed")),
        "and the run says the file was not taken: {traced:?}"
    );
    assert!(
        traced
            .iter()
            .any(|line| line.contains("hover resident left warming")),
        "and that the resident was left standing by rather than let go: {traced:?}"
    );
    assert!(
        mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains(r#""command":["stop"]"#)),
        "with its film stopped, so it stands by idle rather than holding a file it never took: {:?}",
        mpv_ipc::noted_lines()
    );

    // `EngineIdle::Seconds(0)` lets the standby resident expire on the next tick: standby is the
    // state `tick` reaps from.
    let previous_idle = CONFIG
        .lock()
        .map(|config| config.video_engine_idle)
        .unwrap_or(EngineIdle::Away);
    if let Ok(mut config) = CONFIG.lock() {
        config.video_engine_idle = EngineIdle::Seconds(0);
    }
    mpv_resident::tick();
    if let Ok(mut config) = CONFIG.lock() {
        config.video_engine_idle = previous_idle;
    }

    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "a TTL of nothing lets the resident it left standing by go at once"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.contains("mpv resident let go (ttl)")),
        "and the run says which half of the TTL let it go: {:?}",
        pin_trace::noted_lines()
    );
}

/// A resident whose first load failed serves the next hover: failure leaves it standby (not
/// ended), so the next hover whose `video-params` is answered is loaded on the same pid and spawns
/// no second player.
/// WHY: ending the resident on failure made every hover begin a player, miss the still-unopened
/// pipe, kill it and begin another; keeping it standby lets the next hover find the pipe open.
#[test]
fn a_resident_whose_first_load_failed_serves_the_next_hover() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    let _ = take_last_spawned_command();

    // First hover: `video-params` is never answered, so the resident cannot confirm the file open.
    let first = a_hover(&a_film(), 55).expect("a player of the hover's own");
    assert_ne!(first.id(), pid, "the resident could not serve this hover");
    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "and is kept rather than ended for it"
    );
    let _ = take_last_spawned_command();

    // Next hover on the same resident: `video-params` is now answered -> served by the same pid.
    mpv_ipc::clear_noted();
    mpv_ipc::answer_a_read(pid, "video-params", Some("{}"));
    let served = a_hover(&a_film(), 55).expect("the resident, serving this hover");

    assert_eq!(
        served.id(),
        pid,
        "the resident the failed hover left warming is the one that serves the next hover"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "so no second player is begun for it"
    );
    assert!(
        mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains(r#""command":["loadfile""#)),
        "and the file is loaded down its pipe: {:?}",
        mpv_ipc::noted_lines()
    );
}

/// `the_wait_for_the_pipe(begun_now)` is `Some(PIPE_UP_WAIT)` only for a resident this hover began
/// and `None` for one already standing (its pipe is long open; waiting would pay the retry wait for
/// nothing).
///
/// WHY assert the rule, not `serve`'s choice: in a test build `mpv_ipc` notes the line and opens
/// nothing, so `load_file` and `load_file_within` emit identical bytes (`mpv_ipc::load_file_line`)
/// and the two calls are indistinguishable; `serve` calls `the_wait_for_the_pipe`, so the rule has
/// one copy.
#[test]
fn only_a_just_begun_resident_is_waited_on_for_its_pipe() {
    assert_eq!(
        mpv_resident::the_wait_for_the_pipe(true),
        Some(mpv_resident::PIPE_UP_WAIT),
        "a resident begun for this hover may not have its pipe yet, so its file is waited on"
    );
    assert_eq!(
        mpv_resident::the_wait_for_the_pipe(false),
        None,
        "a resident that was already standing is offered its line at once, with no wait at all"
    );
}

/// Ending a hover on a served resident stops its film instead of killing it: `stop_video_playback`
/// sends `{"command":["stop"]}`, clears `media.video_process`, and `the_resident_pid` still names
/// the resident for the next hover.
#[test]
fn a_finished_hover_stops_the_resident_and_does_not_kill_it() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    mpv_ipc::answer_a_read(pid, "video-params", Some("{}"));
    let served = a_hover(&a_film(), 55).expect("the resident, serving this hover");
    mpv_ipc::clear_noted();

    let mut media = hover_media(served);
    stop_video_playback(&mut media);

    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "the hover ending leaves the resident standing"
    );
    assert!(media.video_process.is_none(), "with no player on screen");
    assert!(
        mpv_ipc::noted_lines()
            .iter()
            .any(|line| line.contains(r#""command":["stop"]"#)),
        "and the film stopped on it rather than the player ended: {:?}",
        mpv_ipc::noted_lines()
    );
}

/// A player that is not the resident is killed as before: `kill_player_process` ends it
/// (`media.video_process == None`) and forgets its pipe record (`mpv_ipc::answers_properties`
/// false).
#[test]
fn any_other_player_is_killed_as_before() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let _resident = a_resident(true);
    let mut command = engine_processes::hidden_command("cmd");
    let player = video_playback::spawn_player(&mut command).expect("a noted player");
    let pid = player.id();
    mpv_ipc::remember_pipe(pid, "a-pipe-of-its-own", false);
    assert!(mpv_ipc::answers_properties(pid), "the player is held");

    let mut media = hover_media(player);
    kill_player_process(&mut media);

    assert!(
        media.video_process.is_none(),
        "a player that is not the resident is ended"
    );
    assert!(
        !mpv_ipc::answers_properties(pid),
        "and the pipe it was told on went with it"
    );
}

/// `the_resident_may_be_reaped` for every `EngineIdle` shape: `Seconds(60)` at 60 s standby (not
/// 59 s), `Seconds(0)` at once, `Indefinite` never, and `Away` on either clock — `idle_for` at
/// least `afk_timer_seconds` while the user is present, or the run gone away
/// (`src/app/afk.rs::engine_is_idle`).
#[test]
fn the_ttl_item_says_when_a_standby_resident_expires() {
    let _room = the_room_to_itself();

    let minute = Duration::from_secs(60);
    let year = Duration::from_secs(365 * 24 * 60 * 60);

    assert!(
        !mpv_resident::the_resident_may_be_reaped(
            false,
            false,
            EngineIdle::Seconds(60),
            minute - Duration::from_secs(1)
        ),
        "a resident kept for a minute is kept until it has stood by that long"
    );
    assert!(mpv_resident::the_resident_may_be_reaped(
        false,
        false,
        EngineIdle::Seconds(60),
        minute
    ));
    assert!(
        mpv_resident::the_resident_may_be_reaped(
            false,
            false,
            EngineIdle::Seconds(0),
            Duration::ZERO
        ),
        "a resident let go as soon as its hover ends is let go at once"
    );
    assert!(
        !mpv_resident::the_resident_may_be_reaped(false, false, EngineIdle::Indefinite, year),
        "one kept for the life of the app never expires"
    );

    // `Away` honours both clocks in `afk::engine_is_idle`: the run's away clock (backdated below)
    // and the resident's own standby time against `afk_timer_seconds` while the user stays present.
    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }
    crate::app::afk::note_activity();
    assert!(
        !mpv_resident::the_resident_may_be_reaped(
            false,
            false,
            EngineIdle::Away,
            Duration::from_secs(59)
        ),
        "a user at the keyboard keeps the resident while it has stood by less than the timer"
    );
    assert!(
        mpv_resident::the_resident_may_be_reaped(false, false, EngineIdle::Away, minute),
        "and one that has stood by the whole timer is let go even while the user is present"
    );
    crate::app::afk::note_activity_at_tick_ms(
        crate::app::seam::tick_millis().saturating_sub(60_000),
    );
    assert!(
        mpv_resident::the_resident_may_be_reaped(false, false, EngineIdle::Away, Duration::ZERO),
        "and one who is away lets it go"
    );
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    crate::app::afk::reset_activity_for_test();
}

/// `serving` and `pin_owned` residents are never reaped under any `EngineIdle` and any elapsed
/// time; only a standby one (`false, false`) is let go once its TTL expires.
#[test]
fn a_serving_or_pin_owned_resident_is_never_reaped() {
    let year = Duration::from_secs(365 * 24 * 60 * 60);

    for idle in [
        EngineIdle::Seconds(0),
        EngineIdle::Seconds(60),
        EngineIdle::Indefinite,
    ] {
        assert!(
            !mpv_resident::the_resident_may_be_reaped(true, false, idle, year),
            "the picture on screen is never let go: {idle:?}"
        );
        assert!(
            !mpv_resident::the_resident_may_be_reaped(false, true, idle, year),
            "and neither is a pin's: {idle:?}"
        );
    }
    assert!(
        mpv_resident::the_resident_may_be_reaped(false, false, EngineIdle::Seconds(60), year),
        "the one that is let go is the standby resident its TTL has run out on"
    );
}

/// A hover whose launch signature (`LaunchSignature`: program, subtitles, hwdec,
/// `behind_the_host`, input conf) differs from the standing resident's ends it with trace
/// `mpv resident let go (mismatch)` and begins a new one; the same settings keep the same pid.
#[test]
fn a_changed_launch_signature_restarts_the_resident() {
    let _room = the_room_to_itself();
    // Pin Mode off (no hover host): the signature the resident below is begun with.
    let _stand = ResidentStand::new(false);
    let pid = a_resident(false);

    // Same settings (Pin Mode off = no hover host): the next hover serves on the same resident.
    mpv_ipc::answer_a_read(pid, "video-params", Some("{}"));
    let _ = a_hover(&a_film(), 55).expect("the resident, serving this hover");
    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "the same settings are the same resident"
    );

    // A hosted hover (`behind_the_host = true`, no `--ontop`) is a different launch signature.
    assert!(
        !mpv_resident::the_signature_still_stands(
            &pinned_nowhere_signature(),
            &a_signature_behind_a_host()
        ),
        "the two bands are two launches"
    );
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_enabled = true;
    }
    pin_trace::clear_noted();

    let _ = a_hover(&a_film(), 55);

    assert_ne!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "a hover that asks for another player is not served by this one"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.contains("mpv resident let go (mismatch)")),
        "and the run says why the standing one was let go: {:?}",
        pin_trace::noted_lines()
    );
}

/// Synthetic `LaunchSignature` for a top-level hover launch (`behind_the_host = false`); only
/// `behind_the_host` differs from `a_signature_behind_a_host`.
fn pinned_nowhere_signature() -> mpv_resident::LaunchSignature {
    mpv_resident::LaunchSignature {
        program: PathBuf::from("mpv.exe"),
        subtitles: false,
        hw_accel: true,
        behind_the_host: false,
        input_conf: None,
    }
}

/// Same synthetic signature for a hosted hover thumbnail launch (`behind_the_host = true`).
fn a_signature_behind_a_host() -> mpv_resident::LaunchSignature {
    mpv_resident::LaunchSignature {
        behind_the_host: true,
        ..pinned_nowhere_signature()
    }
}

/// `kill_stray_video_process` spares the resident: it acts on `VIDEO_PID`, which a served hover
/// publishes as the resident's pid, and skips it via `mpv_resident::holds_the_pid`.
#[test]
fn the_stray_sweep_spares_the_resident() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    VIDEO_PID.store(pid, Ordering::SeqCst);

    kill_stray_video_process();

    assert_eq!(
        mpv_resident::the_resident_pid(),
        Some(pid),
        "the resident outlives the sweep that would have taken a stray"
    );
}

/// A pin that took the resident over (`mpv_resident::a_pin_took_it_over`) drops the resident record
/// (the player is the pin's); once the pin closes, `tick` begins nothing eagerly and the next
/// resident is begun lazily when asked for (`a_resident`).
#[test]
fn a_pin_that_took_the_resident_over_leaves_the_next_hover_to_begin_one() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    let pid = a_resident(true);
    VIDEO_PID.store(pid, Ordering::SeqCst);
    mpv_resident::a_pin_took_it_over();

    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "the resident is the pin's now, and no longer this app's to serve with"
    );

    scene_the_pin_closed();
    pin_trace::clear_noted();
    mpv_resident::tick();

    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "no resident is begun while nothing is hovered"
    );
    assert!(
        !pin_trace::noted_lines()
            .iter()
            .any(|line| line.contains("mpv resident begun pid")),
        "and the run says none was begun: {:?}",
        pin_trace::noted_lines()
    );

    let warmed = a_resident(true);
    assert_ne!(
        warmed, pid,
        "a fresh one is begun when a hover asks for one, not the pin's"
    );
}

/// `mpv_resident::tick` begins no resident: with nothing hovered it leaves `the_resident_pid` as
/// `None`; a resident is begun only by a serve.
#[test]
fn an_idle_tick_begins_no_resident() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    mpv_resident::tick();

    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "nothing hovered leaves no idle resident standing"
    );
}

/// Closes the pin that took the resident over: no pin state and `VIDEO_PID` cleared.
fn scene_the_pin_closed() {
    stand_pin(None);
    VIDEO_PID.store(0, Ordering::SeqCst);
}

/// A resident registers its pid for the Shell-unlist road at `begun`:
/// `mpv_resident::begun` calls `ffplay_window::note_a_window_to_unlist(pid)` beside
/// `note_a_player_about_to_show(pid, true)`.
///
/// WHY: `--idle=yes --force-window=yes` gives the resident a real top-level window with no file,
/// which mpv may show before the eager pass styles it, so the Shell can list a taskbar button
/// titled `No file`. `eager_ex_style` (`WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW`) is written before the
/// show; `note_a_window_to_unlist` names the pid for the road that can still unlist a window after
/// it is shown (`ffplay_window::unlist_the_awaited_window`).
#[test]
fn a_resident_names_its_window_for_the_shells_lists() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);
    ffplay_window::forget_the_window_to_unlist();

    let pid = a_resident(true);

    assert_eq!(
        ffplay_window::the_window_to_unlist(),
        Some(pid),
        "the window the resident is begun with is the one the Shell must not list: a button titled \
         `No file` is not one the user asked for"
    );

    ffplay_window::forget_the_window_to_unlist();
}

/// Once `shut_down_the_resident` latches `SHUTTING_DOWN` (before taking the resident down),
/// `mpv_resident::serve` declines a late hover and rechecks the latch under the resident lock so a
/// racing hover cannot spawn a resident behind the shutdown: `serve` returns `None`, no resident
/// stands, nothing is spawned, and the old pid is gone.
#[test]
fn a_shutdown_latch_stops_a_late_serve_and_resident_begin() {
    let _room = the_room_to_itself();
    let _stand = ResidentStand::new(true);

    /// Clears the shutdown latch on drop, even on assertion failure (`reset_shutting_down_for_test`).
    struct LatchStand;
    impl Drop for LatchStand {
        fn drop(&mut self) {
            mpv_resident::reset_shutting_down_for_test();
        }
    }
    let _latch = LatchStand;

    let pid = a_resident(true);
    mpv_resident::shut_down_the_resident();
    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "the shutdown ended the resident that stood"
    );

    mpv_ipc::clear_noted();
    let _ = take_last_spawned_command();
    let served = mpv_resident::serve(&a_film(), 55, false, (100, 100, 1400, 800));

    assert!(
        served.is_none(),
        "a hover arriving after shutdown began is not served by a new resident"
    );
    assert_eq!(
        mpv_resident::the_resident_pid(),
        None,
        "and no resident was begun behind the shutdown"
    );
    assert!(
        take_last_spawned_command().is_none(),
        "nothing at all was spawned: the late hover falls back to beginning its own player outside the resident"
    );
    assert_ne!(pid, 0);
}
