use super::*;

// WS-H: kill a superseded relaunch before it can publish, and show only the current generation.
//
// A release-then-instant-regrab strands the first gesture's relaunch: it lands and is shown at a
// stale box although a newer gesture superseded it. Each relaunch bumps `PIN_PLAYER_GENERATION`,
// reaps the superseded in-flight player BEFORE spawning (`reap_superseded_relaunch`), tags the new
// `PIN_PENDING_RELAUNCH` (`note_pinned_relaunch`), and places/shows only while its generation is
// current (`pending_relaunch_is_current`, `show_current_replacement`, `revalidate_shown_replacement`).
// GOTCHA: only the player no picture is drawn from is superseded: `reap_superseded_relaunch` leaves
// a standing source (`pin_film_thumbnail::the_source_is_standing`) alive and only forgets its record;
// that player is retired by `src/ui/preview_window/video_retire.rs::retire_replaced_player` once the
// replacement takes over.
// XREF: `src/ui/preview_window/pin_playback.rs::relaunch_pinned_player`.

/// Film pin standing at `content` (`overlay_pin`, path `ws-h-supersede.mkv`, `PinChrome::always()`),
/// pending relaunch cleared; returns an unused `RecordedPinWindow` recorder bound as `_window`.
fn a_film_pin(content: ScreenRegion) -> RecordedPinWindow {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("ws-h-supersede.mkv");
    stand_pin(Some(pin));
    clear_pending_pinned_relaunch();
    RecordedPinWindow::new(0x1000)
}

/// State effects of a relaunch without starting a player: `VIDEO_PID = pid`, `note_pinned_relaunch(pid)`
/// (tags `PIN_PENDING_RELAUNCH` with the current generation), and `PinTransport::begun(from, true, holding)`.
/// UNIT: `from` in seconds (`PinTransport::started`/`paused_at`); `holding` sets `paused_at`/`pending_hold`.
fn fake_relaunch(pid: u32, from: f64, holding: bool) {
    VIDEO_PID.store(pid, Ordering::SeqCst);
    note_pinned_relaunch(pid);
    update_pin_transport(|transport| transport.begun(from, true, holding));
}

/// Put back the pin and `VIDEO_PID` captured at test start and clear the pending record;
/// `PIN_PLAYER_GENERATION` is monotonic and is not rewound.
fn restore(previous_pin: Option<PinnedPreview>, previous_pid: u32) {
    clear_pending_pinned_relaunch();
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
}

/// `kill_superseded_player` on a pid never `note_player_process`ed: `is_player_pid_alive` is false
/// (`video_process_image_for` None), so it forgets the engine-process record and clears `VIDEO_PID`
/// (CAS `pid -> 0`); `kill_superseded_player(0)` returns true with nothing to do.
#[test]
fn kill_path_reaps_and_clears() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);

    assert!(
        kill_superseded_player(101),
        "a superseded player is confirmed gone"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "its pid is cleared, so no show path can find it and no audio survives it"
    );
    assert!(
        kill_superseded_player(0),
        "killing nothing is already reaped"
    );

    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
}

/// A superseded in-flight relaunch is reaped and traced: `reap_superseded_relaunch` sees
/// `the_source_is_standing(101)` false, kills pid 101, clears `VIDEO_PID`, forgets `PIN_PENDING_RELAUNCH`,
/// and logs `relaunch superseded before it stood pid 101` via `note_pin_trace!`; a standing source
/// would be left alive (record cleared only).
#[test]
fn a_superseded_relaunch_is_dropped_and_named_in_one_line() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let _window = a_film_pin(content);
    pin_trace::clear_noted();

    // A replacement begun and never handed the picture: no source/registration stands for 101, so
    // `the_source_is_standing` is false and a newer relaunch kills it.
    fake_relaunch(101, 10.0, false);
    assert_eq!(
        pending_pinned_relaunch().map(|pending| pending.pid),
        Some(101),
        "the replacement is in flight"
    );

    assert_eq!(
        reap_superseded_relaunch(),
        Some(101),
        "the unpublished replacement dies before it can publish"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "its pid goes with it, so no show path can find it"
    );
    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "and the record is forgotten rather than left to stack the next spawn behind"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line == "relaunch superseded before it stood pid 101"),
        "and the run says which player was dropped, in one line: {:?}",
        pin_trace::noted_lines()
    );

    restore(previous_pin, previous_pid);
}

/// `PIN_PLAYER_GENERATION` bumps once per relaunch; `note_pinned_relaunch(pid)` tags the pending record
/// with `current_pinned_generation()`, so `pending_relaunch_is_current()` holds until a later bump.
/// `note_pinned_relaunch(0)` (failed launch) clears the record.
#[test]
fn generations_tag_relaunches_and_move_only_on_a_relaunch() {
    let before = current_pinned_generation();

    note_pinned_relaunch(103);
    assert_eq!(
        pending_pinned_relaunch().map(|pending| (pending.pid, pending.generation)),
        Some((103, before)),
        "a relaunch tags the generation that is current"
    );
    assert!(pending_relaunch_is_current(), "so it is showable");

    // A later relaunch's own bump (the generation is monotonic and never rewound): the older record is
    // now superseded -> `pending_relaunch_is_current()` false.
    PIN_PLAYER_GENERATION.fetch_add(1, Ordering::AcqRel);
    assert_ne!(
        current_pinned_generation(),
        before,
        "a relaunch is a new generation"
    );
    assert!(
        !pending_relaunch_is_current(),
        "and what the older one began is superseded by it"
    );

    note_pinned_relaunch(0);
    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "a relaunch that never came up leaves nothing in flight"
    );
    clear_pending_pinned_relaunch();
}

/// `end_pin_beside_the_state` reaps a pending relaunch rather than clearing the record under a live
/// kill: confirmed gone -> killed, `VIDEO_PID` cleared, `PIN_PENDING_RELAUNCH` forgotten; if still
/// pending (unconfirmed) its pid goes to `retire_orphaned_player` and the record is cleared.
#[test]
fn teardown_reaps_a_confirmed_in_flight_relaunch() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let _window = a_film_pin(content);
    fake_relaunch(101, 10.0, false);
    assert_eq!(
        pending_pinned_relaunch().map(|pending| pending.pid),
        Some(101),
        "the relaunch is in flight"
    );

    end_pin_beside_the_state();

    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "the confirmed kill takes the record with it"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "and its pid: no orphan ffplay, no zombie audio, nothing to publish"
    );

    restore(previous_pin, previous_pid);
}

/// `retire_orphaned_player(pid)`: pid 0 ignored; confirmed gone (`end_retired_player == Gone`) clears
/// `VIDEO_PID` via `clear_video_process_state` and never parks; an unconfirmed kill is pushed (deduped)
/// into `ORPHANED_VIDEO_KILLS`, which `settle_video_retirement` -> `settle_orphaned_video_kills` drains
/// every tick (pinned or not). A fake pid is never alive (`video_process_image_for` None), so the parked
/// half is stood by hand: the test proves a confirmed kill clears `VIDEO_PID` and parks nothing, and
/// the tick settle reaps a parked pid and empties the list.
#[test]
fn orphan_reaper_retries_to_confirmation() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);

    // Confirmed kill on the spot: `retire_orphaned_player` clears `VIDEO_PID` and never touches the list.
    retire_orphaned_player(101);
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "a kill confirmed on the spot clears the pid with it"
    );
    assert!(
        orphaned_video_kills().is_empty(),
        "so nothing stranded is handed on"
    );

    // Parked by hand (the fake pid never answers alive, so `retire_orphaned_player` never parks it):
    // `settle_video_retirement` (every tick, pinned or not) reaps 101 and `retain` drops it once Gone.
    orphaned_video_kills_push_for_test(101);
    settle_video_retirement();
    assert!(
        orphaned_video_kills().is_empty(),
        "the reaper drops only confirmed-gone kills, and only by reaping them"
    );

    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
}

/// `reap_superseded_relaunch` is one helper called by `relaunch_pinned_player` BEFORE spawning the
/// replacement (`PIN_PLAYER_GENERATION` bump -> reap -> spawn -> `note_pinned_relaunch` ->
/// `show_current_replacement`): a stale player must be dying before its replacement exists, never
/// published in a start-to-kill window. A confirmed kill clears `PIN_PENDING_RELAUNCH` (and
/// `VIDEO_PID`); an unconfirmed one leaves the record pending for the next retry.
#[test]
fn superseded_kill_clears_the_record_for_the_next_spawn() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let _window = a_film_pin(content);
    fake_relaunch(101, 10.0, false);

    assert_eq!(
        reap_superseded_relaunch(),
        Some(101),
        "the unpublished relaunch dies before any replacement is spawned"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "its pid goes with it, so the spawn starts from nothing published"
    );
    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "and the record is forgotten rather than left for the spawn to stack on"
    );

    restore(previous_pin, previous_pid);
}

/// `show_current_replacement(pid, content)` gates on `pending_relaunch_is_current()`: a superseded
/// generation returns before `ensure_video_window_topmost` and retries `reap_superseded_relaunch`
/// (kill, clear pending record and `VIDEO_PID`) instead of placing anything.
#[test]
fn gated_show_refuses_a_superseded_generation() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let _window = a_film_pin(content);
    fake_relaunch(101, 10.0, false);
    // Bump the generation without reaping: the pending record is superseded but still pending — the
    // state an unconfirmed (still-alive) supersede-kill leaves behind (`reap_superseded_relaunch`
    // keeps the record until death is confirmed).
    PIN_PLAYER_GENERATION.fetch_add(1, Ordering::AcqRel);
    assert!(
        !pending_relaunch_is_current(),
        "the in-flight relaunch is superseded but not yet reaped"
    );

    show_current_replacement(101, content);

    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "the refused show retries the kill rather than dropping it"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "and reaps its pid with it"
    );

    restore(previous_pin, previous_pid);
}

/// `revalidate_shown_replacement(pid)` closes `show_current_replacement`'s non-atomic gate-to-show
/// race: a generation bump landing between gate and show hides the just-shown window (only while
/// `VIDEO_PID == pid`, via `hide_pinned_player_window`) and retries `reap_superseded_relaunch`.
/// Stood by hand here: `fake_relaunch` leaves `VIDEO_PID == 101` and a pending record, then the
/// generation is bumped; no window exists for 101 (`video_window_for` returns `None`, so the hide is
/// a no-op) and the test proves the pending record is forgotten and `VIDEO_PID` cleared.
#[test]
fn revalidation_hides_a_player_condemned_mid_show() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let _window = a_film_pin(content);
    fake_relaunch(101, 10.0, false);
    PIN_PLAYER_GENERATION.fetch_add(1, Ordering::AcqRel);

    revalidate_shown_replacement(101);

    assert_eq!(
        pending_pinned_relaunch(),
        None,
        "the condemned show retries the kill rather than leaving it published"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "its pid goes with it: hidden (a no-op with no window up) and reaped"
    );

    restore(previous_pin, previous_pid);
}
