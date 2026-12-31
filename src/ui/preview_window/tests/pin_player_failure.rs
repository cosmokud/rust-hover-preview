use super::*;

// A player ended on purpose for a relaunch (the cover road) is not a file that failed.
// `pin_media_failed_before_a_frame` (`src/ui/preview_window/pin_lifecycle.rs`) is the other
// side of `pin_media_is_alive`, and both must read the same in-flight fact:
// `a_relaunch_is_in_flight()` (`PIN_PENDING_RELAUNCH`, set by `note_pinned_relaunch`). Without
// it, a tick after a step's killed player sees a gone player inside `PIN_PLAYER_GIVE_UP`
// (3 s) and shows the failure mark before the replacement arrives — the "window breaks
// permanently" on the cross after a Next.

/// Video behind the pin: `CURRENT_MEDIA` holds a `MediaType::Video` loading `MediaData` (no
/// `video_process`, so `is_video_process_running()` is false); ffplay stood available, mpv
/// absent, video engine FFmpeg. Returns the previous media for restore.
fn stand_a_video(width: u32, height: u32) -> Option<MediaData> {
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    stand_mpv_in(Some(false));
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut media = create_loading_media(width, height);
    media.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    previous
}

#[test]
fn a_covers_own_player_is_not_a_failed_file() {
    let _room = the_room_to_itself();

    let previous_media = stand_a_video(640, 360);
    let previous_pin = take_pin_for_a_test();
    VIDEO_PID.store(0, Ordering::SeqCst);

    let path = PathBuf::from("pin-player-failure.mkv");
    install(take_up_pinned_window(&path, (100, 80, 800, 320)));
    let started = Some(Instant::now());

    // `VIDEO_PID == 0`, no `video_process`, no relaunch pending: the gone player inside the
    // 3 s window reads as a failed file (`Some(path)`).
    assert_eq!(
        pin_media_failed_before_a_frame(started).as_deref(),
        Some(path.as_path()),
        "a player that is gone with nothing on its way is read as a failed file",
    );

    // Relaunch in flight (`note_pinned_relaunch(1)` + `VIDEO_PID = 1`): the gone player must
    // answer `None`, or the pin shows the failure cross before the replacement lands.
    VIDEO_PID.store(1, Ordering::SeqCst);
    note_pinned_relaunch(1);
    assert_eq!(
        pin_media_failed_before_a_frame(started),
        None,
        "a player a relaunch replaced is not a file that failed",
    );

    // Pending relaunch cleared (replacement settled): with nothing in flight the gone player is
    // read as a failed file again.
    clear_pending_pinned_relaunch();
    assert_eq!(
        pin_media_failed_before_a_frame(started).as_deref(),
        Some(path.as_path()),
        "with no relaunch in flight, a gone player is a failed file again",
    );

    VIDEO_PID.store(0, Ordering::SeqCst);
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_video_engine_in(None);
}
