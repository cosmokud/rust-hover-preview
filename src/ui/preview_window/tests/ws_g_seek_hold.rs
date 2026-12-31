use super::*;

// WS-G: seekbar press/drag/release semantics over a pinned film.
//
// CONTRACT: press and drag on the track tell the player nothing and the film plays on; only the
// release seeks. mpv: a successful in-place `mpv_ipc::seek_absolute` (same pid, no relaunch).
// FFmpeg (ffplay): no command channel, so one relaunch at the aimed second (`RestartReason::Seek`).
//
// INVARIANT: the band never goes empty on a seek: `FreezeRoad::Dc` may cover it with a captured
// still and end the outgoing player at once; otherwise the outgoing picture stays and the player is
// parked (`video_retire::retire_replaced_player`) until the replacement stands. With no film host
// (these tests) the DC capture is rejected, so the parked road is observed: trace
// `player restarted for seek from <old> to <new>`, never `player ended while standing`.
//
// XREF: `src/ui/preview_window/pin_playback.rs::{seek_pinned_playback, relaunch_pinned_player}`,
// `src/ui/preview_window/pin_film_thumbnail.rs::{stand_the_outgoing_picture_from_its_dc, hand_the_picture_over}`.

/// Stands a `MediaType::Video` `MediaData` (320x240) in `CURRENT_MEDIA` — what
/// `current_media_type()` reads to route `seek_pinned_playback` — and returns the previous slot
/// for the caller to restore.
fn stand_video_media() -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

/// Banded video pin at `content` for `film` (`overlay = false`, `hides_chrome = false`: caption and
/// transport strip have rows of their own, not over the picture): live transport bar, duration
/// 200 s, playing from 0.0 not held, volume level 40.
fn a_banded_video_pin(film: &Path, content: ScreenRegion) -> PinnedPreview {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = film.to_path_buf();
    pin.transport_bar = true;
    pin.transport_live = true;
    pin.overlay = false;
    pin.hides_chrome = false;
    pin.caption = pinned_caption_height(96, Some(MediaType::Video));
    pin.transport.begun(0.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    pin
}

/// Current scrub aim in seconds (`PinTransport::seeking`), or `None` when no aim is armed.
fn the_seek_aim() -> Option<f64> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.transport.seeking))
}

/// Exact JSON IPC line `mpv_ipc::seek_absolute(seconds)` writes: 3-decimal absolute seek + newline.
fn the_seek_line(seconds: f64) -> String {
    format!(r#"{{"command":["seek",{seconds:.3},"absolute"],"async":true}}"#) + "\n"
}

/// A press and drag on the transport track tell the player nothing on either engine route: no
/// ffplay pause post (`pause_posts() == 0`), no relaunch (`restart_count() == 0`), no host hide ask,
/// and the aim (`the_seek_aim`) moves with the drag. The second is only known at the release, so
/// nothing about the film may change before then.
#[test]
fn a_seek_press_and_scrub_tell_the_player_nothing_on_either_route() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("seek-press-tells-nothing.mkv");

    for (engine, mpv, ffplay) in [
        (VideoEngine::Mpv, true, false),
        (VideoEngine::Ffmpeg, false, true),
    ] {
        stand_mpv_in(Some(mpv));
        stand_ffplay_in(Some(ffplay));
        stand_video_engine_in(Some((engine, true)));
        stand_pin(Some(a_banded_video_pin(&film, content)));
        ffplay_window::clear_pause_posts();
        mpv_ipc::clear_noted();
        clear_restart_count();
        let hides = pin_film_host::host_hides_asked();

        let bar = pinned_transport_geometry().expect("a banded video pin carries a bar");
        let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
        let window = RecordedPinWindow::new(0x1000);
        let what = format!("{engine:?}");
        assert!(
            unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
            "the track is the bar's to act on ({what})"
        );
        let press_aim = the_seek_aim().expect("an aimed second for the scrub to move");
        assert!(
            unsafe { pinned_transport_drag(HWND(0x1000 as *mut _), bar.width / 4) },
            "a step along the bar is the track's while an aim stands ({what})"
        );
        assert_ne!(
            the_seek_aim(),
            Some(press_aim),
            "the step moves the aim under the hand ({what})"
        );

        assert_eq!(
            ffplay_window::pause_posts(),
            0,
            "no pause key: a toggle would stop the film the moment the hand took the bar ({what})"
        );
        assert_eq!(
            restart_count(),
            0,
            "and no player is ended while the second is still being chosen ({what})"
        );
        assert_eq!(
            pin_film_host::host_hides_asked(),
            hides,
            "and the picture is never taken off the screen for a press ({what})"
        );

        // Release belongs to its own test; call it only to clear the aim before the next engine pass.
        let _ = unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) };
        mpv_ipc::forget_pipe(101);
        mpv_ipc::clear_noted();
        clear_restart_count();
    }

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A seek release on FFmpeg's route is one relaunch at the aimed second (`restart_count() == 1`,
/// reason `Seek`, trace `player restarted for seek`) and spends the aim (`the_seek_aim() == None`).
/// mpv's route writes exactly one `seek_absolute` line down its pipe and relaunches nothing
/// (`restart_count() == 0`). On both routes `host_hides_asked()` is unchanged; the FFmpeg pass
/// also checks that the pin window records no `PinWindowCall::Repaint` and that no
/// `film host hidden while a pin lives` trace appears.
#[test]
fn a_seek_release_restarts_once_and_the_film_stays_on_screen() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("seek-release-restarts-once.mkv");

    // FFmpeg player: no command channel, so a seek is a relaunch.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_pin(Some(a_banded_video_pin(&film, content)));
    clear_restart_count();
    pin_trace::clear_noted();
    let hides = pin_film_host::host_hides_asked();

    let bar = pinned_transport_geometry().expect("a banded video pin carries a bar");
    let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
    let window = RecordedPinWindow::new(0x1000);
    assert!(unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) });
    assert!(unsafe { pinned_transport_drag(HWND(0x1000 as *mut _), bar.width / 4) });
    assert!(unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) });

    assert_eq!(restart_count(), 1, "one seek, one player begun");
    assert_eq!(
        last_restart_reason(),
        Some(RestartReason::Seek),
        "and the line says what it was for"
    );
    assert_eq!(
        the_seek_aim(),
        None,
        "and the aim is spent by the release rather than left standing"
    );
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "the host the picture is drawn in is never hidden for a relaunch"
    );
    assert!(
        !window
            .calls()
            .iter()
            .any(|call| matches!(call, PinWindowCall::Repaint)),
        "and the pin's window is not repainted for a relaunch: there is no cover to take down and          nothing of the picture to put back"
    );
    let lines = pin_trace::noted_lines();
    assert!(
        !lines
            .iter()
            .any(|line| line.starts_with("film host hidden while a pin lives")),
        "and a run says nothing was taken off the screen: {lines:?}"
    );

    // mpv: same hand, player seeks in place over its pipe; nothing relaunched.
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    clear_restart_count();
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    VIDEO_PID.store(101, Ordering::SeqCst);
    stand_pin(Some(a_banded_video_pin(&film, content)));
    let hides = pin_film_host::host_hides_asked();

    let bar = pinned_transport_geometry().expect("a banded video pin carries a bar");
    let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
    assert!(unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) });
    assert!(unsafe { pinned_transport_drag(HWND(0x1000 as *mut _), bar.width / 4) });
    let aim = the_seek_aim().expect("the second the hand stopped at");
    assert!(unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) });
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![the_seek_line(aim)],
        "mpv is taken to the aimed second while it runs"
    );
    assert_eq!(restart_count(), 0, "and no player is begun again for it");
    assert_eq!(
        pin_film_host::host_hides_asked(),
        hides,
        "and nothing of the picture is hidden on that route either"
    );

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    clear_restart_count();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A seek release does not kill the outgoing FFmpeg player on the spot: with no film host the DC
/// cover is rejected, so `relaunch_pinned_player` parks pid 101 via
/// `video_retire::retire_replaced_player` and the loop ends it once the replacement stands.
///
/// The relaunch trace `player restarted for seek from 101 to <new>` proves `VIDEO_PID` still named
/// the on-screen player when the relaunch read it: a release that ended it first would have
/// cleared `VIDEO_PID` and traced `from 0`, leaving nothing for the retirement to hold. No
/// `player ended while standing` trace appears.
#[test]
fn a_seek_release_ends_no_player_before_its_replacement_can_draw() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 420, 320);
    let film = PathBuf::from("seek-release-ends-nothing.mkv");

    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_pin(Some(a_banded_video_pin(&film, content)));
    clear_restart_count();
    pin_trace::clear_noted();

    let bar = pinned_transport_geometry().expect("a banded video pin carries a bar");
    let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
    let window = RecordedPinWindow::new(0x1000);
    assert!(unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) });
    assert!(unsafe { pinned_transport_drag(HWND(0x1000 as *mut _), bar.width / 4) });
    assert!(unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) });

    assert_eq!(
        restart_count(),
        1,
        "the seek is one relaunch on this engine"
    );
    let lines = pin_trace::noted_lines();
    assert!(
        lines
            .iter()
            .any(|line| line.starts_with("player restarted for seek from 101 to ")),
        "the player on screen is still the one the relaunch replaces, so nothing ended it: {lines:?}"
    );
    assert!(
        !lines
            .iter()
            .any(|line| line.starts_with("player ended while standing")),
        "no end is written against a picture that is still on screen: {lines:?}"
    );

    clear_restart_count();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}
