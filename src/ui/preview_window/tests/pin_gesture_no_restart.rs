use super::*;

// INVARIANT: a gesture does not touch the film. The pinned film is a DWM thumbnail of a source window
// a gesture never re-places or resizes (`pin_film_thumbnail::place_the_source`; `the_source_placements`
// stays 0), so a press, move, drag, resize and their ends are this app's own window work: no key
// posted, no player killed or begun again, nothing hidden, no `RestartReason` line written.
// The only relaunches left are the ones `RestartReason` names: `Seek` (ffplay seek relaunch),
// `Subtitle`, `End` (pass-end rewind), `Engine` (handover / adopted begin / hold-release fallback) and
// `Sound` (silent-film ladder); `Volume` has no production producer and no gesture/resize reason
// exists (`src/ui/preview_window/pin_playback.rs::RestartReason`).

/// Stand a `MediaType::Video` in `CURRENT_MEDIA` and the route stand-ins (`stand_ffplay_in`,
/// `stand_mpv_in`) at the given answers; returns the previous media slot for cleanup.
fn stand_video_media(ffplay: bool, mpv: bool) -> Option<MediaData> {
    stand_ffplay_in(Some(ffplay));
    stand_mpv_in(Some(mpv));
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

/// A playing film pin at `content`: overlay chrome, `path = film`, `PinTransport::begun(30.0, up=true,
/// holding=false)`, duration 200 s, `PinVolume::level = playing_at = 40`.
fn a_playing_film_pin(film: &str, content: ScreenRegion) -> PinnedPreview {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from(film);
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    pin
}

/// Assert the gesture left the film alone: `VIDEO_PID` is still `pid`, `restart_count() == 0` and
/// `last_restart_reason() == None` (no `relaunch_pinned_player`, so no relaunch cover either).
fn nothing_of_the_film_was_touched(pid: u32, what: &str) {
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        pid,
        "the player is the one the gesture found, with no kill behind it ({what})"
    );
    assert_eq!(
        restart_count(),
        0,
        "and no player was begun again for it ({what})"
    );
    assert_eq!(
        last_restart_reason(),
        None,
        "so no reason line was written, and there is no reason a gesture could write ({what})"
    );
}

/// A press that never moves is a press plus its release and touches no player on either route
/// (FFmpeg/ffplay and mpv): same `VIDEO_PID`, `restart_count() == 0`, `last_restart_reason() == None`,
/// and the pin stays up, pressed and then released.
#[test]
fn a_press_with_no_movement_does_nothing_to_the_film_on_either_route() {
    let _room = the_room_to_itself();

    for (ffplay, mpv, what) in [
        (true, false, "FFmpeg's route"),
        (false, true, "mpv's route"),
    ] {
        let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
        let previous_pin = take_pin_for_a_test();
        let previous_media = stand_video_media(ffplay, mpv);
        clear_restart_count();

        let content = (100, 80, 420, 320);
        let film = format!("a-click-does-nothing-{ffplay}.mkv");
        let pin = a_playing_film_pin(&film, content);
        let route = video_route(&pin.path);
        assert!(
            matches!(route, VideoRoute::Ffplay) == ffplay
                && matches!(route, VideoRoute::Mpv) == mpv,
            "the test stands on {what}, and the route says {route:?}"
        );
        stand_pin(Some(pin));

        let window = a_window_at(content);
        begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);
        assert!(
            pin_is_dragging(),
            "the press is the pin's own and the window it stands in is selected ({what})"
        );
        assert!(pinned(), "the pin is still up after the press ({what})");
        nothing_of_the_film_was_touched(101, what);

        // No move between press and release: the release alone ends the drag cleanly.
        assert!(
            finish_pin_drag(HWND(0x1000 as *mut _), &window),
            "the release is the drag's own ({what})"
        );
        nothing_of_the_film_was_touched(101, what);
        assert!(
            pinned() && !pin_is_dragging(),
            "and the pin is still up and no longer carried, exactly as a click left it ({what})"
        );

        clear_restart_count();
        stand_mpv_in(None);
        stand_ffplay_in(None);
        stand_pin(previous_pin);
        VIDEO_PID.store(previous_pid, Ordering::SeqCst);
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            *media = previous_media;
        }
    }
}

/// A full drag and a resize of an FFmpeg film keep the same player from press to release: same
/// `VIDEO_PID`, no restart or reason, and no source re-placement (`the_source_placements` counts
/// `pin_film_thumbnail::place_the_source`; the source is sized once at adoption and a gesture changes
/// only the pin/host box, so the film the pin draws has no gap).
#[test]
fn a_drag_and_a_resize_keep_the_same_player_throughout() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media(true, false);
    clear_restart_count();
    pin_film_thumbnail::clear_the_source_placements();

    let content = (100, 80, 420, 320);
    stand_pin(Some(a_playing_film_pin(
        "a-drag-touches-nothing.mkv",
        content,
    )));
    assert_eq!(
        video_route(&PathBuf::from("a-drag-touches-nothing.mkv")),
        VideoRoute::Ffplay,
        "the test is about FFmpeg's player, which is the route the kill road was for"
    );

    for (action, travelling, what) in [
        (PinDragAction::Move, (60, -40), "a drag"),
        (
            PinDragAction::Resize(edge(false, false, true, false)),
            (80, 0),
            "a resize",
        ),
    ] {
        let before = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        let window = a_window_at(before);
        begin_pin_drag(HWND(0x1000 as *mut _), &window, action, true);
        assert!(pin_is_dragging(), "{what} begins a drag");
        nothing_of_the_film_was_touched(101, what);

        for step in 1..=4 {
            super::probes::step_the_pin_drag_by(travelling.0 / 4 * step, travelling.1 / 4 * step);
            unsafe { apply_pin_drag(HWND(0x1000 as *mut _)) };
            nothing_of_the_film_was_touched(101, &format!("{what}, step {step}"));
        }

        let after = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
            .expect("a pin up");
        assert_ne!(after, before, "{what} really moved the window");

        assert!(
            finish_pin_drag(HWND(0x1000 as *mut _), &window),
            "{what} is let go of through its release"
        );
        nothing_of_the_film_was_touched(101, &format!("{what}, let go"));
        if matches!(action, PinDragAction::Resize(_)) {
            assert!(
                PIN_BOX_REQUEST
                    .lock()
                    .ok()
                    .and_then(|request| *request)
                    .is_some(),
                "a resize asks for its media to be laid out again at the box it settled on"
            );
            drain_pin_box_request();
        }
    }

    assert_eq!(
        pin_film_thumbnail::the_source_placements(),
        0,
        "and the thumbnail's source is never placed for a gesture: it was placed once, at the \
         film's own size, and a gesture moves only the box (see `pin_film_thumbnail`)"
    );

    clear_restart_count();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A repeated button-down arriving during a drag is the same gesture, not a new one: `begin_pin_drag`
/// ignores it while a drag is in hand and the hand still reads down (`the_hand_is_on_the_button`) or
/// this window still holds capture (`the_window_holds_the_pointer`). Re-anchoring `from`/`window`
/// would leave `apply_pin_drag` zero travel, so the window would follow only the sliver since the
/// last echo.
/// XREF: `src/ui/preview_window/pin_drag.rs::begin_pin_drag`.
#[test]
fn a_button_down_handed_again_does_not_anchor_the_drag_over() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let content = (100, 80, 420, 320);
    let before = content;
    stand_pin(Some(a_playing_film_pin(
        "a-repeated-button-down.mkv",
        content,
    )));
    let window = a_window_at(before);

    // Published left-down true (`publish_pin_media_press`), so `the_hand_is_on_the_button` holds; the
    // press begins the drag from where the pointer is (`step_the_pin_drag_by` moves `from` back).
    publish_pin_media_press(true, false);
    assert!(left_button_down(), "the hand is on the button");
    begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);
    assert!(pin_is_dragging(), "the press begins the drag");

    super::probes::step_the_pin_drag_by(60, 40);
    unsafe { apply_pin_drag(HWND(0x1000 as *mut _)) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.window_box())),
        Some((before.0 + 60, before.1 + 40, before.2 + 60, before.3 + 40)),
        "the window is the hand's for the travel from the press"
    );

    // A second `begin_pin_drag` for the same button, with the pointer now reported at 120, 80 travel
    // (`step_the_pin_drag_by` re-anchors `from` to `at - (120, 80)`).
    super::probes::step_the_pin_drag_by(120, 80);
    begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);
    assert!(
        pin_is_dragging(),
        "and the gesture is still the one in hand"
    );

    // No pointer move for the echo: the echo guard keeps `from`, so `apply_pin_drag` still measures
    // the full `(120, 80)` from the original press; re-anchoring would make it zero.
    unsafe { apply_pin_drag(HWND(0x1000 as *mut _)) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.window_box())),
        Some((before.0 + 120, before.1 + 80, before.2 + 120, before.3 + 80)),
        "and the window follows the hand from the press that began the drag, not from the echo"
    );

    assert!(
        finish_pin_drag(HWND(0x1000 as *mut _), &window),
        "the release is the drag's own end"
    );
    publish_pin_media_press(false, false);
    stand_pin(previous_pin);
}

/// A window that holds the capture is a hand that has not let go, whatever the published button says:
/// `begin_pin_drag`'s echo guard accepts `the_window_holds_the_pointer` as well as
/// `the_hand_is_on_the_button`. The hook-published level can be a tick stale while a cold player
/// builds its first frame (`the_left_button_is_down_now`); a press read as new would anchor the drag
/// at the current pointer and the window would follow by nothing.
#[test]
fn a_press_under_a_held_pointer_does_not_anchor_the_drag_over_on_a_stale_button() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let content = (100, 80, 420, 320);
    stand_pin(Some(a_playing_film_pin(
        "a-stale-button-under-a-held-pointer.mkv",
        content,
    )));
    let window = a_window_at(content);
    let pin_window = HWND(0x1000 as *mut _);

    // The press takes the pointer for the drag it begins (probe: `the_pointer_is_held_by`).
    publish_pin_media_press(true, false);
    super::probes::the_pointer_is_held_by(pin_window);
    begin_pin_drag(pin_window, &window, PinDragAction::Move, true);
    assert!(pin_is_dragging(), "the press begins the drag");

    super::probes::step_the_pin_drag_by(90, 50);
    unsafe { apply_pin_drag(pin_window) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.window_box())),
        Some((
            content.0 + 90,
            content.1 + 50,
            content.2 + 90,
            content.3 + 50
        )),
        "the window is the hand's for the travel it has made from the press"
    );

    // Hook tick is behind: published left-down is false while the window still holds the pointer.
    publish_pin_media_press(false, false);
    assert!(!left_button_down(), "the published state is a tick behind");

    begin_pin_drag(pin_window, &window, PinDragAction::Move, true);
    assert!(pin_is_dragging(), "the gesture is still the one in hand");

    // The echo guard must still fire on the capture alone: `apply_pin_drag` keeps the full
    // `(90, 50)` travel from the original press.
    unsafe { apply_pin_drag(pin_window) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.window_box())),
        Some((
            content.0 + 90,
            content.1 + 50,
            content.2 + 90,
            content.3 + 50
        )),
        "and the window still follows the hand from the press that began the drag"
    );

    assert!(
        finish_pin_drag(pin_window, &window),
        "the release is the drag's own end"
    );
    super::probes::let_the_pointer_go();
    publish_pin_media_press(false, false);
    stand_pin(previous_pin);
}

/// Capture taken while the hand is still on the button does not end the gesture: `pin_capture_lost`
/// keeps the drag and marks it hook-carried (`delivered = false`) when `the_hand_is_on_the_button()`,
/// because a player a step begins makes its own window and can take capture as it starts. Dropping
/// the drag there would leave a pin that cannot be moved or resized while the film is loading.
/// XREF: `src/ui/preview_window/pin_drag.rs::{pin_capture_lost, settle_pinned_engine_drag}`.
#[test]
fn a_capture_taken_mid_drag_leaves_the_gesture_in_the_loops_hands() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let content = (100, 80, 420, 320);
    stand_pin(Some(a_playing_film_pin(
        "a-capture-taken-mid-drag.mkv",
        content,
    )));
    let window = a_window_at(content);

    publish_pin_media_press(true, false);
    begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);
    assert!(pin_is_dragging(), "the press begins the drag it always did");

    // The window of a player the pin's own step began takes the pointer, with the hand still down.
    pin_capture_lost(&window);

    assert!(
        pin_is_dragging(),
        "a pointer taken is not the hand letting go of the window"
    );
    assert!(
        pin_drag_is_carried(),
        "and the loop carries it off the button's own state from here"
    );

    super::probes::step_the_pin_drag_by(70, 30);
    unsafe { settle_pinned_engine_drag(HWND(0x1000 as *mut _)) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.window_box())),
        Some((
            content.0 + 70,
            content.1 + 30,
            content.2 + 70,
            content.3 + 30
        )),
        "so the window still follows the hand, capture or no capture"
    );

    // Release: the hook-published button level ends a carried drag (`settle_pinned_engine_drag` ->
    // `finish_pin_drag`); this window never sees a `WM_LBUTTONUP` for the capture it lost.
    publish_pin_media_press(false, false);
    unsafe { settle_pinned_engine_drag(HWND(0x1000 as *mut _)) };
    assert!(!pin_is_dragging(), "and the release is the gesture's end");

    stand_pin(previous_pin);
}

/// A level change on an FFmpeg film begins no player: `settle_pin_volume` settles `MediaType::Video`
/// through `pin_level_settled_by` (the `Mixed` arm: `ask_the_ffplay_its_level` ->
/// `audio_session::ask_the_mixer`) and records `playing_at = level`; no relaunch, no `RestartReason`.
#[test]
fn a_volume_change_begins_no_player() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media(true, false);
    clear_restart_count();

    let mut pin = a_playing_film_pin("a-volume-change-begins-nothing.mkv", (100, 80, 420, 320));
    pin.volume.level = 70;
    pin.volume.playing_at = 40;
    stand_pin(Some(pin));

    settle_pin_volume();

    assert_eq!(
        restart_count(),
        0,
        "FFmpeg's level is its session's, so the change replaces nothing"
    );
    assert_eq!(
        last_restart_reason(),
        None,
        "and no reason line is written, because no player was begun"
    );
    assert_eq!(
        pinned_playback_state().map(|(_, _, _, volume)| volume.playing_at),
        Some(70),
        "and the bar knows the level the player was told"
    );
    clear_restart_count();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `the_hand_is_on_the_button` is `the_left_button_is_down_now() || left_button_down()`: the live
/// `GetKeyState` reading and the hook-published level are one question asked of two clocks, and
/// either saying down wins (a drag ended on a tick-old up is a window dropped under a live hand).
/// XREF: `src/ui/preview_window/pin_drag.rs::the_hand_is_on_the_button`.
#[test]
fn the_button_itself_is_asked_as_well_as_the_one_the_hook_published() {
    let _room = the_room_to_itself();

    publish_pin_media_press(false, false);
    super::probes::let_the_button_answer_for_itself();
    assert!(
        !the_hand_is_on_the_button(),
        "nothing published and nothing down on the machine is no hand on the button"
    );
    super::probes::the_button_is_down_now(true);
    assert!(
        the_hand_is_on_the_button(),
        "and the machine's own answer is a hand on the button, published or not"
    );

    // Live reading back on the published fallback; published alone is still an answer.
    super::probes::let_the_button_answer_for_itself();
    publish_pin_media_press(true, false);
    assert!(the_hand_is_on_the_button(), "the hook's word is a hand too");
    publish_pin_media_press(false, false);
}
