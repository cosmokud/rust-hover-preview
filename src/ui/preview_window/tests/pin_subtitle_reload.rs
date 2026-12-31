use super::super::subtitle_files::VideoSubtitlesSetting;
use super::*;

/// Swap `CURRENT_MEDIA` for a bare `MediaType::Video` (`create_loading_media(320, 240)`, no
/// player process): the `current_media_type() == Some(MediaType::Video)` answer the reload
/// guards (`reload_pinned_subtitles`, `reload_adopted_subtitles`) ask for. Returns the previous
/// media for `restore_media`.
fn stand_video_media() -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

fn restore_media(previous: Option<MediaData>) {
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// A standing pin on `film` at `content`, playing from 30 s (`PinTransport::begun(30.0, true,
/// false)`), duration 200 s, subtitle track 0, volume 40. No player process is begun: the tests
/// below ask what subtitle reload/step/relaunch decides, not what a player draws.
fn a_pin_playing(film: &Path, content: ScreenRegion) -> PinnedPreview {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = film.to_path_buf();
    pin.transport.begun(30.0, true, false);
    pin.transport.duration = Some(200.0);
    pin.transport.subtitle = Some(0);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    pin
}

/// Late subtitle copy for a pinned film (`pin_playback.rs::reload_pinned_subtitles`), both routes:
/// mpv receives `sub-add <copy> "select"` over its pipe in place (same pid, no relaunch); the
/// FFmpeg route cannot be told and only marks the copy pending for the next relaunch
/// (`preload_the_subtitles_for_the_next_relaunch`), whose `-vf` chain names the cached copy
/// (`video_launch::subtitle_filter`). No player is begun for a copy; a hover is never relaunched
/// for one (the next hover draws the copy).
#[test]
fn a_pin_hands_its_late_copied_subtitles_to_mpv_and_preloads_them_for_ffplays_next_relaunch() {
    let _room = the_room_to_itself();
    let _setting = VideoSubtitlesSetting::stood_at(true);

    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let film = PathBuf::from("pin-subtitle-reload-film.mkv");
    let folder = a_copied_track(&film, &PathBuf::from("sub0.ass"));
    stand_pin(Some(a_pin_playing(&film, (100, 80, 420, 320))));
    clear_restart_count();

    // mpv route: the copy is handed to the running player (pid 101) over its pipe; nothing is
    // begun again, so restart count stays 0 and `VIDEO_PID` is unchanged.
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    mpv_ipc::remember_pipe(101, "a-subtitle-pipe", false);

    assert!(
        reload_pinned_subtitles(&film),
        "a pin showing the film is handed the copy that just landed"
    );
    assert_eq!(
        restart_count(),
        0,
        "and no player is begun again: the picture on screen is the one the film plays on"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        101,
        "the player is the one it was, so there is no handover and no audio to hand over"
    );
    let commands = mpv_ipc::noted_lines();
    assert_eq!(
        commands.len(),
        1,
        "one command, and it is the file: {commands:?}"
    );
    assert!(
        commands[0].contains("\"sub-add\"")
            && commands[0].contains("sub0.ass")
            && commands[0].contains("\"select\""),
        "mpv is told to add the copy and draw it: {commands:?}"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle added without a restart")),
        "and the run says the copy cost no restart"
    );

    // FFmpeg route: the player can be told nothing, so the copy is only preloaded for the next
    // relaunch — no restart, no restart reason, no decode now.
    clear_restart_count();
    mpv_ipc::forget_pipe(101);
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    VIDEO_PID.store(101, Ordering::SeqCst);
    pin_trace::clear_noted();
    assert!(
        reload_pinned_subtitles(&film),
        "the copy is answered on the engine that cannot be told as well"
    );
    assert_eq!(
        restart_count(),
        0,
        "and no player is begun for it: the copy is preloaded, not a reason for a swap"
    );
    assert_eq!(
        last_restart_reason(),
        None,
        "so nothing says a relaunch happened"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle preloaded for the next relaunch")),
        "and the run says the copy is waiting for one: {:?}",
        pin_trace::noted_lines()
    );

    // Next relaunch activates it: the launch's `-vf` chain names the cached copy
    // (`video_launch::subtitle_filter`) and `take_the_pending_subtitles` writes the carry trace.
    pin_trace::clear_noted();
    restart_pinned_player(&film, (100, 80, 420, 320), 30.0, false, RestartReason::Seek);
    let launched = take_last_spawned_command().expect("a player begun for the seek");
    assert!(
        launched.args.windows(2).any(|pair| pair[0] == "-vf"
            && pair[1].contains("subtitles=")
            && pair[1].contains("sub0.ass")),
        "the relaunch draws the copy: {:?}",
        launched.args
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle carried into a relaunch")),
        "and the one line that says so is written: {:?}",
        pin_trace::noted_lines()
    );

    // Another film's copy is dropped at the pinned-path check: nothing to preload for, no restart.
    assert!(
        !reload_pinned_subtitles(&PathBuf::from("pin-subtitle-reload-other.mkv")),
        "an answer about another film is dropped"
    );
    assert_eq!(restart_count(), 1, "and nothing is begun for it");

    // `MediaType::NativeVideo` fails the `MediaType::Video` guard: the media engine has no
    // subtitle path, so nothing is reloaded or begun.
    let mut engine_video = create_loading_media(320, 240);
    engine_video.media_type = MediaType::NativeVideo;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(engine_video);
    }
    assert!(
        !reload_pinned_subtitles(&film),
        "a pin an engine is drawing is refused"
    );
    assert_eq!(restart_count(), 1, "and it begins nothing either");

    // No standing pin (`pinned_playback_state` -> None) is refused too.
    stand_pin(None);
    assert!(
        !reload_pinned_subtitles(&film),
        "no pin is nothing to begin again"
    );
    assert_eq!(restart_count(), 1, "and nothing is begun with none up");

    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    restore_media(previous_media);
    clear_restart_count();
    mpv_ipc::clear_noted();
    pin_trace::clear_noted();
    mpv_ipc::forget_pipe(101);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    let _ = std::fs::remove_dir_all(&folder);
}

/// Cache a `ProbedGeometry::Measured` for `film` with a derived subtitle copy at track 0, plus a
/// real `sub0.ass` file in a temp folder (returned for the test to remove). `video_copy_ready`
/// answers true (switch on, derived is `Some`); `video_subtitle_copy` only returns an existing
/// file (`dimensions.rs`).
fn a_copied_track(film: &Path, name: &Path) -> PathBuf {
    let folder = std::env::temp_dir().join(format!(
        "preview-subtitle-copy-{}",
        film.file_stem()
            .map(|stem| stem.to_string_lossy().into_owned())
            .unwrap_or_else(|| "film".to_string()),
    ));
    std::fs::create_dir_all(&folder).expect("a folder for the copied track is creatable");
    let copy = folder.join(name);
    std::fs::write(&copy, b"[Script Info]\n").expect("a stand-in copy is writable");
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: film.to_path_buf(),
            version: file_version(film),
        },
        ProbedGeometry::Measured(VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            crop: None,
            duration: Some(200.0),
            subtitles: SubtitleStreams { count: 1, first: 0 },
            sidecar: None,
            derived: Some(DerivedSubtitles {
                tracks: vec![Some(copy)],
                fonts: None,
            }),
            subtitle_codecs: vec!["ass".to_string()],
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }),
    );
    folder
}

/// Cache a `ProbedGeometry::Measured` for `film` with `subtitles: SubtitleStreams { count, first:
/// 0 }` and no derived copies: the answer `video_subtitles` reads for `step_pinned_subtitle`'s
/// `next_subtitle`.
fn stand_subtitle_streams(film: &Path, count: usize) {
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: film.to_path_buf(),
            version: file_version(film),
        },
        ProbedGeometry::Measured(VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            crop: None,
            duration: Some(200.0),
            subtitles: SubtitleStreams { count, first: 0 },
            sidecar: None,
            derived: None,
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }),
    );
}

/// `T` (`PinCommand::NextSubtitle` -> `step_pinned_subtitle`) on both routes: FFmpeg steps by
/// relaunching with the next track (`next_subtitle`, `PinTransport::subtitle` written before the
/// relaunch); mpv receives `{"command":["cycle","sub"],"async":true}` over its pipe
/// (`mpv_ipc::cycle_subtitles`) with no relaunch and no app-side index write.
///
/// Both routes are stood in (installed-player and engine-choice slots), never read from the
/// machine (`stand_mpv_in`, `stand_ffplay_in`, `stand_video_engine_in`).
#[test]
fn a_pinned_film_steps_its_subtitles_by_a_relaunch_on_ffplay_and_by_a_command_on_mpv() {
    let _room = the_room_to_itself();
    let _setting = VideoSubtitlesSetting::stood_at(true);

    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let film = PathBuf::from("pin-subtitle-step-film.mkv");
    stand_subtitle_streams(&film, 2);
    stand_pin(Some(a_pin_playing(&film, (100, 80, 420, 320))));
    clear_restart_count();

    // FFmpeg route: stepping begins the player again with the next track (restart count 1) and
    // writes the chosen index. mpv is stood out so only the FFmpeg arm can answer.
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    step_pinned_subtitle();
    assert_eq!(
        restart_count(),
        1,
        "a film FFmpeg plays steps to the next track by a relaunch"
    );
    assert_eq!(
        pinned_subtitle(),
        Some(1),
        "and the choice is written down, as it is for every relaunch this one survives"
    );

    // mpv route: mpv owns its track list and reports no index back; the step is `cycle sub` down
    // the pipe, nothing begun, and `PinTransport::subtitle` keeps the value the FFmpeg half set.
    clear_restart_count();
    mpv_ipc::clear_noted();
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    // Restore pid 101 and its pipe: the FFmpeg half's noted relaunch overwrote `VIDEO_PID` and
    // forgot the old pipe (`relaunch_pinned_player`).
    VIDEO_PID.store(101, Ordering::SeqCst);
    mpv_ipc::remember_pipe(101, "test-pipe", false);
    step_pinned_subtitle();
    assert_eq!(
        restart_count(),
        0,
        "mpv draws its own tracks, so the key begins nothing"
    );
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["cycle","sub"],"async":true}"#
        )],
        "the step is mpv's own word for walking its tracks, written down the pipe it listens on"
    );
    assert_eq!(
        pinned_subtitle(),
        Some(1),
        "and it does not claim a track it never chose: mpv is the one that chose"
    );

    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    restore_media(previous_media);
    clear_restart_count();
}

/// Adopted hover player that predates its film's ready subtitle copy (`pin_playback.rs::
/// reload_adopted_subtitles`, called after take-up): `VideoSubtitlesReady` already fired while no
/// pin stood, so this is the only correction point. mpv gets the copy over the pipe in place
/// (`add_the_subtitles_to_the_player`); a non-mpv player is checked with `player_draws_subtitles`
/// (already drawing -> refused) and otherwise preloads the copy for its next relaunch without
/// restarting.
#[test]
fn an_adopted_pin_is_handed_the_copy_it_predates_without_a_relaunch() {
    let _room = the_room_to_itself();

    // Subtitles switch on for the test (`VideoSubtitlesSetting::stood_at(true)`): sets
    // `config.video_subtitles` and holds `SUBTITLE_SWITCH_TESTS` until drop.
    let _setting = VideoSubtitlesSetting::stood_at(true);
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let film = PathBuf::from("pin-subtitle-reload-adopted.mkv");
    let folder = a_copied_track(&film, &PathBuf::from("sub0.ass"));
    stand_pin(Some(a_pin_playing(&film, (100, 80, 420, 320))));

    // The adopted player is recorded as drawing no subtitles (`note_player_subtitles`, the
    // ffplay launch record when no subtitle filter was named). The copy is already cached/on disk.
    note_player_subtitles(&film, false);
    clear_restart_count();

    // mpv route: the adopted player (pid 101) is left running and handed `sub-add ... "select"`
    // over its pipe — the second decode a relaunch would cost is avoided.
    stand_mpv_in(Some(true));
    stand_ffplay_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    mpv_ipc::clear_noted();
    mpv_ipc::remember_pipe(101, "an-adopted-subtitle-pipe", false);
    assert!(
        reload_adopted_subtitles(&film),
        "a player begun before the copy existed is handed it now that it does"
    );
    assert_eq!(restart_count(), 0, "and no player is begun again for it");
    assert_eq!(
        mpv_ipc::noted_lines().len(),
        1,
        "the copy is the one command the adopted player is sent"
    );

    // FFmpeg route: copy preloaded for the next relaunch only; no restart (restart count 0) and
    // the preload trace line is written.
    clear_restart_count();
    mpv_ipc::forget_pipe(101);
    stand_mpv_in(Some(false));
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
    assert!(
        reload_adopted_subtitles(&film),
        "a player that can be told nothing has the copy to carry"
    );
    assert_eq!(
        restart_count(),
        0,
        "and no player is begun for it: the copy waits for a relaunch of the user's"
    );
    assert!(
        pin_trace::noted_lines()
            .iter()
            .any(|line| line.starts_with("subtitle preloaded for the next relaunch")),
        "and the run says so: {:?}",
        pin_trace::noted_lines()
    );

    // Recorded as drawing subtitles (`note_player_subtitles(&film, true)`): the non-mpv route
    // refuses (nothing on screen to correct, nothing to preload).
    note_player_subtitles(&film, true);
    assert!(
        !reload_adopted_subtitles(&film),
        "a player already drawing subtitles has nothing to preload"
    );
    assert_eq!(restart_count(), 0, "and nothing is begun for one");

    // No copy in the geometry cache for `other`: `video_copy_ready` fails first, whatever the
    // player draws (`note_player_subtitles(&other, false)`).
    let other = PathBuf::from("pin-subtitle-reload-adopted-none.mkv");
    stand_pin(Some(a_pin_playing(&other, (100, 80, 420, 320))));
    note_player_subtitles(&other, false);
    assert!(
        !reload_adopted_subtitles(&other),
        "no copy ready is nothing to reload for"
    );
    assert_eq!(restart_count(), 0, "and nothing is begun");

    // A hosted hover player moved into the pin (ffplay route, not drawing subtitles): still no
    // relaunch — preload only, same answer as the plain FFmpeg route above.
    stand_pin(Some(a_pin_playing(&film, (100, 80, 420, 320))));
    let host = unsafe { hover_film_host::take_up_the_hover_film_host((100, 80, 420, 320)) }
        .expect("a host standing in for the moved hover");
    // `take_up_the_hover_film_host` reuses or creates the hover host (created hidden off-display)
    // and places it at the box; `keep_a_window_of_the_suite_unseen` layers it at alpha 0 so no
    // visible host rectangle reaches the desktop for the test.
    unsafe { keep_a_window_of_the_suite_unseen(host) };
    hover_film_host::note_hover_film_host_player(101, &film);
    note_player_subtitles(&film, false);
    assert!(
        reload_adopted_subtitles(&film),
        "the copy is preloaded for a player that cannot be told"
    );
    assert_eq!(restart_count(), 0, "and nothing is begun");
    unsafe { hover_film_host::take_down_the_hover_film_host() };
    assert!(!unsafe { IsWindow(host) }.as_bool(), "the stand goes");

    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    restore_media(previous_media);
    clear_restart_count();
    clear_pending_subtitles();
    mpv_ipc::clear_noted();
    mpv_ipc::forget_pipe(101);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    let _ = std::fs::remove_dir_all(&folder);
}
