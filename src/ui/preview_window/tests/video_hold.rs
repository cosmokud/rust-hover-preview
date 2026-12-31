use super::*;

/// Measured `VideoGeometry` fixture: 640x360 displayed shape (raw frame equal), no crop, no
/// duration/subtitles/derived; `sidecar` is the cached answer read back by
/// `src/ui/preview_window/dimensions.rs::video_sidecar`.
fn measured_carrying(sidecar: Option<PathBuf>) -> VideoGeometry {
    VideoGeometry {
        width: 640,
        height: 360,
        frame_width: 640,
        frame_height: 360,
        crop: None,
        duration: None,
        subtitles: SubtitleStreams::default(),
        sidecar,
        derived: None,
        subtitle_codecs: Vec::new(),
        attachment_codecs: Vec::new(),
        subtitle_extraction_failed: false,
    }
}

/// `measured_carrying` wrapped in `ProbedGeometry::Measured`.
fn measured_with(sidecar: Option<PathBuf>) -> ProbedGeometry {
    ProbedGeometry::Measured(measured_carrying(sidecar))
}

/// Cache `geometry` as `path`'s probe answer under the same `VideoGeometryKey` (`path` +
/// `file_version`) that `cached_video_geometry` asks with.
fn probed_as(path: &Path, geometry: ProbedGeometry) {
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: path.to_path_buf(),
            version: file_version(path),
        },
        geometry,
    );
}

/// `player_wait` contract: `Arrived` iff `window_up && player_alive` (cap included); `Abandoned`
/// if `!player_alive` (even with a window up) or `waited >= VIDEO_START_WAIT_SECS`; else `None`
/// (alive with no window yet: still starting).
#[test]
fn waits_for_a_player_only_until_it_is_there_or_gone() {
    let cap = Duration::from_secs(VIDEO_START_WAIT_SECS);

    assert_eq!(
        player_wait(true, true, Duration::ZERO),
        Some(PlayerWait::Arrived),
        "a player with a window up is the video"
    );
    assert_eq!(
        player_wait(false, true, Duration::from_secs(1)),
        None,
        "a player still starting is a wait that goes on"
    );
    assert_eq!(
        player_wait(true, false, Duration::ZERO),
        Some(PlayerWait::Abandoned),
        "what a dead player leaves behind is a handle, not a preview"
    );
    assert_eq!(
        player_wait(false, false, Duration::ZERO),
        Some(PlayerWait::Abandoned),
        "a player that is gone is not coming back to put a window up"
    );
    assert_eq!(
        player_wait(false, true, cap),
        Some(PlayerWait::Abandoned),
        "a start past the cap is not watched any longer"
    );
    assert_eq!(
        player_wait(true, true, cap),
        Some(PlayerWait::Arrived),
        "and a window that is up has arrived, cap or no cap"
    );
}

/// `player_swap_wait` contract: `player_wait`'s rule over the swap's signal (`picture` = the
/// incoming source's registration is the one the host draws) instead of window-up, at the same
/// `VIDEO_START_WAIT_SECS` bound (`pin_film_thumbnail::hand_the_picture_over` changes at that cap
/// too). A dead player abandons whatever else is true: a dead process leaves a window nothing
/// draws into.
#[test]
fn a_swap_is_held_for_its_picture_at_the_swaps_own_bound() {
    assert_eq!(
        player_swap_wait(true, true, Duration::ZERO),
        Some(PlayerWait::Arrived),
        "a picture that has changed hands is the film on screen, however young the start is"
    );
    assert_eq!(
        player_swap_wait(false, true, Duration::ZERO),
        None,
        "a player that has drawn nothing is a wait that goes on, window or no window"
    );
    assert_eq!(
        player_swap_wait(
            false,
            true,
            Duration::from_secs(VIDEO_START_WAIT_SECS) - Duration::from_millis(1)
        ),
        None,
        "and so is one a millisecond short of the swap's own bound"
    );
    assert_eq!(
        player_swap_wait(false, true, Duration::from_secs(VIDEO_START_WAIT_SECS)),
        Some(PlayerWait::Abandoned),
        "past the bound the wait is over and the file is installed as it would have been with no \
         hold at all"
    );
    assert_eq!(
        player_swap_wait(false, false, Duration::ZERO),
        Some(PlayerWait::Abandoned),
        "and a player that is gone has nothing left to be waited for, bound or no bound"
    );
    assert_eq!(
        player_swap_wait(true, false, Duration::ZERO),
        Some(PlayerWait::Abandoned),
        "a picture whose process has died is a picture nothing is drawing into"
    );
}

/// `first_frame_lands` contract: `Some(wait.pos)` iff `wait.generation == generation &&
/// wait.epoch == epoch && !pinned && frame_in_hand`; `None` otherwise (the tick's own repaint
/// stands). On the landing tick only the reveal painter (`paint::render_layered_preview_at` at the
/// hover's layout box) paints, so the tick paint stands down: one ~33 MB 4K BGRA compose instead
/// of two.
///
/// Each refusal is distinct: newer hover (generation moved, that hover installed its own media),
/// hide since (epoch moved), pin took the window over, or frame not yet landed.
#[test]
fn a_held_back_first_frame_is_painted_once_and_by_the_reveal() {
    let wait = FirstFrameWait {
        generation: 7,
        epoch: 3,
        pos: (120, 240),
    };

    assert_eq!(
        first_frame_lands(&wait, 7, 3, false, true),
        Some((120, 240)),
        "a frame that landed on this hover's own wait comes up at the box the hover laid \
             the preview out at"
    );

    assert_eq!(
        first_frame_lands(&wait, 8, 3, false, true),
        None,
        "a newer hover installed its own media, and this tick's repaint is what draws it"
    );
    assert_eq!(
        first_frame_lands(&wait, 7, 4, false, true),
        None,
        "a hide since is the pointer having left the file, so the frame is not put up at all \
             — but the tick's repaint is not stood down for a frame nobody is going to be shown"
    );
    assert_eq!(
        first_frame_lands(&wait, 7, 3, true, true),
        None,
        "a pin up owns the window, and its own painter is the tick's repaint"
    );
    assert_eq!(
        first_frame_lands(&wait, 7, 3, false, false),
        None,
        "a wait whose frame has not landed is a wait that goes on, and nothing is painted for \
             it by either painter"
    );
}

/// `pin_swap_wait` contract: `Arrived` iff `frame_in_hand` (wins regardless of engine state); else
/// `Abandoned` if `!playing || failing`; else `None` (engine playing, nothing drawn yet).
///
/// WHY no elapsed-time bound: a timeout fires on a cold read of a large film and the install it
/// causes puts the placeholder back on screen — the backdrop flash the hold exists to remove.
/// Both ends install the held file the same way (`settle_pin_swap`); `failing` covers the engine's
/// explicit error and a failed picture-only retry.
#[test]
fn a_swap_is_held_for_a_first_frame_until_it_arrives_or_the_engine_gives_it_up() {
    assert_eq!(
        pin_swap_wait(true, true, false),
        Some(PinSwapWait::Arrived),
        "a frame of the file in hand is the video, engine or no engine"
    );
    assert_eq!(
        pin_swap_wait(false, true, false),
        None,
        "an engine that has drawn nothing yet is a wait that goes on"
    );
    assert_eq!(
        pin_swap_wait(false, false, false),
        Some(PinSwapWait::Abandoned),
        "an engine that is gone is not going to draw a frame now"
    );
    assert_eq!(
        pin_swap_wait(false, true, true),
        Some(PinSwapWait::Abandoned),
        "an engine that has said it cannot play the file has said so on the first tick"
    );
    assert_eq!(
        pin_swap_wait(true, true, true),
        Some(PinSwapWait::Arrived),
        "and a frame that did arrive has arrived, whatever else is true of the engine"
    );
    assert_eq!(
        pin_swap_wait(false, false, true),
        Some(PinSwapWait::Abandoned),
        "a gone engine that also gave up is still just one abandoned swap, not two answers"
    );
}

/// External-player half of `PinSwapHold::settle`: a film `ffplay`/`mpv` draws reaches the screen
/// through the pin host's DWM thumbnail registration (`pin_film_thumbnail`).
///
/// The wait asks whether the picture changed hands (`the_source_is_standing_try`), not window-up:
/// a player window appears before it draws, and installing then puts the next film's box over the
/// previous film's last frame. A dead player or `VIDEO_START_WAIT_SECS` from hold start abandons
/// the wait and installs the file like `Arrived` (`settle_pin_swap`).
///
/// A test begins no player (the launch seam notes a `PlayerProcess::Noted` id that never ends), so
/// this asserts the wait going on and the bound ending it; no source registration exists.
#[test]
fn a_swap_of_a_players_film_is_held_for_its_picture_until_the_bound() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.load(Ordering::SeqCst);
    VIDEO_PID.store(0, Ordering::SeqCst);
    VIDEO_HWND.store(0, Ordering::SeqCst);

    let mut held = create_loading_media(640, 360);
    held.media_type = MediaType::Video;
    // `PlayerProcess::Noted` id: alive (`try_wait` -> `Ok(None)` forever), no process behind it
    // (`src/ui/preview_window/video_playback.rs::PlayerProcess`).
    held.video_process = Some(PlayerProcess::Noted(3));
    let file = PinInstallable {
        path: PathBuf::from("the-film-ffplay-draws-in-a-window-of-its-own.mkv"),
        update: PinUpdate {
            content: (10, 20, 650, 380),
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 100,
        },
        media: held,
        audio: None,
        walk: None,
    };

    // No registered source for this player (`the_source_is_standing_try` false) and the hold is
    // young: `player_swap_wait` answers `None` and the pin keeps the old frame.
    let mut starting = PinSwapHold {
        file,
        arc: PinArc::new(),
        started: Instant::now(),
    };
    assert_eq!(
        starting.settle(),
        None,
        "a player that has drawn nothing is a wait that goes on: the window is the old file's box, \
         at the old file's size, until the replacement's picture is what the host is drawing"
    );

    // Past `VIDEO_START_WAIT_SECS`: `Abandoned`, which `settle_pin_swap` installs like `Arrived`.
    starting.started =
        Instant::now() - Duration::from_secs(VIDEO_START_WAIT_SECS) - Duration::from_millis(1);
    assert_eq!(
        starting.settle(),
        Some(PinSwapWait::Abandoned),
        "and the bound is the one the handover is given: a picture that has not changed hands by \
         then is one this app stops waiting for, and the file it was holding for goes into the window"
    );

    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
}

#[test]
fn a_hold_that_has_come_to_its_end_is_the_answer_the_tick_gives() {
    // Serialized with the pin tests (`the_room_to_itself`): a hold that ends on this tick resolves
    // to `PinSwap::Ready` even when abandoned, and an answered `PinLoad` waits for the next tick
    // (`settle_pin_swap`).
    let _room = the_room_to_itself();
    let mut media = create_loading_media(200, 360);
    // `MediaType::Video` = external-player route (`Ffplay`/`Mpv`); `video_process` is `None` here,
    // so `player_swap_wait(picture, alive=false, ..)` abandons at once.
    media.media_type = MediaType::Video;
    let mut hold = Some(PinSwapHold {
        file: PinInstallable {
            path: PathBuf::from("the-film-reached-by-pressing-next.mp4"),
            update: PinUpdate {
                content: (10, 20, 210, 380),
                dpi: 96,
                screen_height: TEST_SCREEN_HEIGHT,
                volume: 100,
            },
            media,
            audio: None,
            walk: None,
        },
        arc: PinArc::new(),
        started: Instant::now(),
    });
    let mut load = Some(PinLoad::answered(
        Path::new("later.png"),
        PinUpdate {
            content: (10, 20, 210, 380),
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 100,
        },
    ));

    // No player alive -> `Abandoned` at once; `settle_pin_swap` installs the held file on either
    // end.
    let swap = settle_pin_swap(&mut hold, &mut load);

    assert!(
        matches!(swap, Some(PinSwap::Ready(_))),
        "the tick a hold comes to an end on installs the file it was holding"
    );
    assert!(
        load.is_some(),
        "a load that answered into a tick already installing a hold waits for the next one"
    );
}

/// `reached_the_end` contract: threshold is `min(max(length - offset, 0), AUDIO_WRAP_MINIMUM)`
/// (1.0 s), or `AUDIO_WRAP_MINIMUM` when `length` is `None`; returns `played >= threshold`. A pass
/// shorter than the 1 s floor is judged by its own remaining length; a stop inside the floor is a
/// player that never played the file.
#[test]
fn a_player_that_has_stopped_is_read_as_the_end_of_its_file_or_not() {
    let length = Some(200.0);

    assert!(
        reached_the_end(Duration::from_secs(200), length, 0.0),
        "a player that played the whole file reached the end of it"
    );
    assert!(
        reached_the_end(Duration::from_secs(31), length, 170.0),
        "and so did one given only the last half minute of it"
    );
    assert!(
        !reached_the_end(Duration::from_millis(80), length, 0.0),
        "a player that stopped the moment it started never played the file, long or not"
    );
    assert!(
        !reached_the_end(Duration::from_millis(80), Some(2_000.0), 0.0),
        "and a file of any length is not read from a stop that short"
    );
    assert!(
        reached_the_end(Duration::from_millis(900), Some(0.5), 0.0),
        "a pass shorter than the moment is read by its own length: it cannot be lived past"
    );
    assert!(
        reached_the_end(Duration::from_secs(2), None, 0.0),
        "a file that says nothing about its length is read by the moment alone"
    );
    assert!(
        !reached_the_end(Duration::from_millis(200), None, 0.0),
        "which is still a moment a player that failed has stopped inside of"
    );
}

/// `pinned_pass_end` mapping, the single rule both end paths read (`wrap_audio_player` for the
/// FFmpeg exit, `pinned_native_audio_end` for the media engine): `Pause` -> `Held` (card held at
/// 0:00 so play restarts from the beginning), `Loop` -> `Wrap`, `Continue` -> `Walk` (pin walk
/// asks the next file, honoring the pin's shuffle).
#[test]
fn a_pinned_pass_ends_by_the_pins_own_end_of_file() {
    assert_eq!(
        pinned_pass_end(PinEndOfFile::Pause),
        PinPassEnd::Held,
        "a sound left where its file ended is held with nothing playing"
    );
    assert_eq!(
        pinned_pass_end(PinEndOfFile::Loop),
        PinPassEnd::Wrap,
        "a looping end of file is the pass gone round again"
    );
    assert_eq!(
        pinned_pass_end(PinEndOfFile::Continue),
        PinPassEnd::Walk,
        "and a step on is the next file of the folder, which the walk is the one that picks"
    );
}

/// `wait_bounded` contract: `Output` on normal exit (pipes drained and reaped by
/// `wait_with_output`), `None` at the deadline after `kill` + `wait`. A timed-out child is ended
/// so a cropdetect pass cannot keep reading a file nobody waits for.
///
/// Stand-ins are console programs (a test never starts ffmpeg), neither touching the network:
/// `echo` finishes however loaded the machine is; `ping -n 30 127.0.0.1` outlives a 50 ms
/// deadline.
#[test]
fn waits_for_a_probes_child_only_until_the_deadline() {
    let quick = engine_processes::hidden_command("cmd")
        .args(["/C", "echo", "a line from the child"])
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .expect("a child that finishes");

    let answered = wait_bounded(quick, Duration::from_secs(VIDEO_PROBE_TIMEOUT_SECS))
        .expect("a child that ends inside the deadline answers with its output");
    assert!(answered.status.success());
    assert!(
        String::from_utf8_lossy(&answered.stdout).contains("a line from the child"),
        "and what it wrote is in the answer, which is the pipe that was drained"
    );

    let slow = engine_processes::hidden_command("ping")
        .args(["-n", "30", "127.0.0.1"])
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .expect("a child that does not finish");
    let pid = slow.id();

    assert!(
        wait_bounded(slow, Duration::from_millis(50)).is_none(),
        "a child that has outrun the deadline is not waited for any longer"
    );
    assert!(
        !engine_processes::is_running(pid),
        "and it is ended rather than left reading a file nobody is waiting for"
    );
}

/// `retirement_after_relaunch` contract, one parked slot: nothing parked -> park
/// `(retiring, replacement, now)`, end none. Same `retiring` pid -> keep its `started`, advance
/// `replacement`, end none. Else `retiring_up` -> park the retiring player (keeping
/// `previous.started`), end `previous.retiring`; otherwise keep `previous.retiring`, end
/// `retiring`. `started` always stays the oldest start so a relaunch chain cannot outlive it.
#[test]
fn a_relaunch_inside_a_wait_never_leaves_a_player_nothing_is_waiting_on() {
    let first = Instant::now();
    let second = first + Duration::from_millis(40);

    // Ordinary relaunch: park `(100, 200, first)`, end nobody.
    let (parked, ended) = retirement_after_relaunch(None, 100, 200, true, first);
    assert_eq!(
        (parked.map(|wait| (wait.retiring, wait.replacement)), ended),
        (Some((100, 200)), None),
        "a player that has put a window up is parked for its replacement and ended by the loop, \
             which is the whole of what parking it is for"
    );

    // Second relaunch before the replacement arrived (`retiring_up == false`): the middle player
    // has no picture to lose, so it is ended and the oldest stays parked.
    let waiting = VideoRetirement {
        retiring: 100,
        replacement: 200,
        started: first,
    };
    let (parked, ended) = retirement_after_relaunch(Some(waiting), 200, 300, false, second);
    assert_eq!(
        ended,
        Some(200),
        "the player in between has put no window up to lose, so it is ended at once rather than \
             left playing for as long as the app runs with nothing waiting on it"
    );
    assert_eq!(
        parked.map(|wait| (wait.retiring, wait.replacement)),
        Some((100, 300)),
        "and what stays parked is the oldest player — still the only picture on screen — with \
             the newest player waited for, so the band is never empty for a whole start"
    );
    assert_eq!(
        parked.map(|wait| wait.started),
        Some(first),
        "with the wait still bounded by the first of the starts rather than re-based on this \
             one, so a chain of relaunches cannot leave a player on screen for ever"
    );

    // Second relaunch whose retiring player has arrived (`retiring_up == true`): it covers the one
    // parked under it, so the previously parked player is ended.
    let (parked, ended) = retirement_after_relaunch(Some(waiting), 200, 300, true, second);
    assert_eq!(
        ended,
        Some(100),
        "a player that has arrived covers the one under it, which has nothing left to be kept \
             on screen for"
    );
    assert_eq!(
        parked.map(|wait| (wait.retiring, wait.replacement)),
        Some((200, 300)),
        "and the wait is now for the player that is on screen, against the one replacing it"
    );

    // Same `retiring` pid parked again: keeps `retiring` and its original `started`, advances
    // `replacement`, ends nobody.
    let (parked, ended) = retirement_after_relaunch(Some(waiting), 100, 300, true, second);
    assert_eq!(
        (parked.map(|wait| (wait.retiring, wait.replacement)), ended),
        (Some((100, 300)), None),
        "the player that is already parked stays the one waited over, because it is the one on \
             screen, and the newer player is what has arrived to replace it"
    );
}

#[test]
fn a_next_track_press_walks_the_files_own_tracks_and_stops_where_there_are_none() {
    assert_eq!(
        next_subtitle(Some(0), 3),
        Some(1),
        "the second of three tracks is the one after the first"
    );
    assert_eq!(
        next_subtitle(Some(2), 3),
        Some(0),
        "and the press wraps at the last of them rather than running off the end"
    );
    assert_eq!(
        next_subtitle(Some(0), 1),
        Some(0),
        "a file with one track has a key that does nothing, which is the same answer a key \
             against a sound's card gives"
    );
    assert_eq!(
        next_subtitle(None, 3),
        Some(0),
        "a file nothing has chosen a track of yet steps onto its first"
    );
    assert_eq!(
        next_subtitle(Some(0), 0),
        None,
        "and a file with no subtitle streams is refused rather than sent a track that is not \
             there, because a refused stream specifier is a player that exits"
    );
}

#[test]
fn a_files_first_subtitle_track_is_the_one_the_player_would_pick_for_itself() {
    // ffprobe 9.0.2's verbatim output from real files: a Matroska with two subtitle tracks whose
    // second is the container default, an MP4 of the same pair whose first is, and a Matroska with
    // the default cleared off both. Line order matters: `index=`, `codec_type=`,
    // `DISPOSITION:default=` per stream, the disposition belonging to the stream above it
    // (`parse_subtitle_streams` reads it against `last_is_subtitle`).
    let second_default = "index=0\n\
                             codec_type=video\n\
                             DISPOSITION:default=0\n\
                             index=1\n\
                             codec_type=audio\n\
                             DISPOSITION:default=0\n\
                             index=2\n\
                             codec_type=subtitle\n\
                             DISPOSITION:default=0\n\
                             index=3\n\
                             codec_type=subtitle\n\
                             DISPOSITION:default=1\n";
    let first_default = "index=0\n\
                            codec_type=video\n\
                            DISPOSITION:default=1\n\
                            index=1\n\
                            codec_type=audio\n\
                            DISPOSITION:default=1\n\
                            index=2\n\
                            codec_type=subtitle\n\
                            DISPOSITION:default=1\n\
                            index=3\n\
                            codec_type=subtitle\n\
                            DISPOSITION:default=0\n";
    let none_default = "index=0\n\
                           codec_type=video\n\
                           DISPOSITION:default=0\n\
                           index=1\n\
                           codec_type=audio\n\
                           DISPOSITION:default=0\n\
                           index=2\n\
                           codec_type=subtitle\n\
                           DISPOSITION:default=0\n\
                           index=3\n\
                           codec_type=subtitle\n\
                           DISPOSITION:default=0\n";

    // Subtitle streams sit at container indices 2 and 3; the reader reproduces FFmpeg's rule —
    // container default if marked, else the first subtitle stream — counting subtitle-relative
    // indices only, the numbering `-sst s:<i>` uses (not the container's own).
    let streams = parse_subtitle_streams(second_default);
    assert_eq!(
        streams.count, 2,
        "the two subtitle streams are counted among themselves"
    );
    assert_eq!(
        streams.first, 1,
        "and where the container's default is the *second* of them, that is the track the \
             player picks for itself — taking the first because it is first would show a different \
             language than the one the file asks for"
    );
    assert_eq!(
        streams.chosen(),
        Some(1),
        "so a relaunch before anything has been chosen names exactly what the player would \
             have picked anyway"
    );

    assert_eq!(
        parse_subtitle_streams(first_default),
        SubtitleStreams { count: 2, first: 0 },
        "the same two tracks in a file whose default is the first of them resolve to the \
             first, and the video and audio defaults above them are not mistaken for tracks: \
             `default = default.or(..)` only ever takes the *first* default marked, and only \
             while the stream it belongs to is a subtitle one"
    );

    assert_eq!(
        parse_subtitle_streams(none_default),
        SubtitleStreams { count: 2, first: 0 },
        "and a file that marks no stream as the default still has a first subtitle track, so \
             an unmarked file resolves to a track rather than to nothing"
    );

    // Empty probe -> `SubtitleStreams::default()` (0 streams), not a panic.
    assert_eq!(
        parse_subtitle_streams(""),
        SubtitleStreams::default(),
        "and a probe that answered nothing is a file with no known tracks, which is answered \
             as a file with none rather than guessed at"
    );
}

/// `parse_video_picture` reads the picture off the first video stream, not off the last
/// `width`/`height` pair: the whole-header `-show_entries` pass prints `width`/`height` for every
/// stream, so non-video streams print `N/A` — a last-pair reader would let a trailing subtitle
/// erase the picture and answer `Unmeasurable` (`probe_video_geometry`).
///
/// The capture is real FFprobe output for a file with embedded subtitle streams (`N/A` pairs
/// included); shape, duration and subtitle streams come out of the same one pass.
#[test]
fn a_picture_survives_the_streams_after_it_that_print_no_width_of_their_own() {
    let probe = "index=0\n\
                 codec_type=video\n\
                 width=1840\n\
                 height=1024\n\
                 DISPOSITION:default=1\n\
                 index=1\n\
                 codec_type=audio\n\
                 DISPOSITION:default=0\n\
                 index=2\n\
                 codec_type=subtitle\n\
                 width=N/A\n\
                 height=N/A\n\
                 DISPOSITION:default=1\n\
                 index=3\n\
                 codec_type=subtitle\n\
                 width=N/A\n\
                 height=N/A\n\
                 DISPOSITION:default=0\n\
                 duration=1440.500000\n";

    assert_eq!(
        parse_video_picture(probe),
        Some((1840, 1024, Some(1440.5))),
        "the picture is the first video stream's, and the `N/A` pairs the two subtitle streams \
         printed after it neither become the shape nor erase it"
    );

    // Picture only, no subtitles: same pass, one fewer stream, same shape; `duration=N/A` -> `None`.
    assert_eq!(
        parse_video_picture(
            "index=0\n\
             codec_type=video\n\
             width=1920\n\
             height=1080\n\
             DISPOSITION:default=1\n\
             index=1\n\
             codec_type=audio\n\
             DISPOSITION:default=0\n\
             duration=N/A\n"
        ),
        Some((1920, 1080, None)),
        "a container that says no length is a file of no known length, which is the same answer \
         as nothing at all — and not a reason to lose the shape it did say"
    );

    // Video-named container with a sound and no picture: `parse_video_picture` -> `None`, so
    // `probe_the_geometry` falls into its audio-only arm (`audio_formats::remember_audio_only`).
    assert_eq!(
        parse_video_picture(
            "index=0\n\
             codec_type=audio\n\
             DISPOSITION:default=1\n\
             duration=210.000000\n"
        ),
        None,
        "a file with no picture in it has no shape to answer, whatever else it holds"
    );
}

/// `parse_video_picture` takes the first video stream only (`seen_video`), matching what
/// `-select_streams v:0` named before the whole-header pass replaced it — so a file with two video
/// streams (e.g. cover art first, feature second) reports the first stream's pair.
#[test]
fn only_the_first_of_two_video_streams_is_the_files_picture() {
    let probe = "index=0\n\
                 codec_type=video\n\
                 width=320\n\
                 height=240\n\
                 DISPOSITION:default=0\n\
                 index=1\n\
                 codec_type=audio\n\
                 DISPOSITION:default=0\n\
                 index=2\n\
                 codec_type=video\n\
                 width=1920\n\
                 height=1080\n\
                 DISPOSITION:default=1\n";

    assert_eq!(
        parse_video_picture(probe),
        Some((320, 240, None)),
        "the first video stream is `v:0`, and taking the last pair instead would hand the hover a \
         box for a stream the file does not open with"
    );
}

#[test]
fn a_key_posted_to_ffplays_player_carries_the_scan_code_its_symbol_is_read_from() {
    let lparam = ffplay_key_lparam(VIDEO_PAUSE_KEY.1).0;

    assert_eq!(
        lparam >> 16,
        VIDEO_PAUSE_KEY.1 as isize,
        "the scan code is what the posted message has to carry: the player is an SDL program \
             and SDL reads a Win32 key message's scan code to work out which key it names, so a \
             message posted without one names no key at all and pauses nothing"
    );
    assert_eq!(lparam & 1, 1, "and the repeat count of one press is one");
    assert_eq!(
        lparam & (1 << 30),
        0,
        "Windows' own auto-repeat bit is deliberately left clear, because a repeated pause \
             would toggle back to playing and a hand resting on the button would flicker instead \
             of holding"
    );
}

/// `video_loop_action` rewind contract: `Rewind { path, content, seconds }` with `seconds` ==
/// `video_launch::rewind_launch_seconds()` (0.0) for a film of any length, and the record carries
/// the file and the box a relaunch needs (`VideoLoop::path`/`content`).
///
/// WHY a relaunch and not a key: `fftools/ffplay.c` (tag `n9.0.2`, `event_loop`) binds every seek
/// key to a fixed increment — `Left`/`Right` 10 s, `Up`/`Down` 60 s, `PageUp`/`PageDown` 600 s or a
/// chapter — and no key goes to the beginning. `Down` (`incr = -60.0`) clamps to 0 on a short clip
/// and looks like go-to-start, but on a 10-minute film it steps 10 -> 9 -> 8 min while the app's
/// zeroed loop clock still reads 0. A record with only a pid and a clock cannot relaunch either.
#[test]
fn a_loop_is_begun_again_from_the_beginning_and_carries_what_the_relaunch_needs() {
    // Position = `from` + 95 ms elapsed = `duration - 0.055`, inside `REWIND_MARGIN_SECS` (0.1 s),
    // for every length — `rewind_due`'s arithmetic does not depend on the file's length.
    let passed = Duration::from_millis(95);

    for duration in [8.0, 61.0, 600.0, 7_200.0] {
        let looped = VideoLoop {
            pid: 1,
            path: PathBuf::from("film.mkv"),
            content: (10, 20, 410, 320),
            from: duration - 0.15,
            duration: Some(duration),
            at: Instant::now() - passed,
        };

        let VideoLoopAction::Rewind {
            path,
            content,
            seconds,
        } = video_loop_action(&looped, true, true)
        else {
            panic!(
                "a film of {duration}s within a tenth of a second of its end has to be begun \
                     again, or it reaches the end of the file and exits"
            );
        };

        assert_eq!(
            seconds, 0.0,
            "a loop begun again at {seconds} of a {duration}s film is not a loop: this player \
                 has no key that goes to the beginning, every seek key it binds is a fixed increment, \
                 and `Down` in particular is sixty seconds back — which is the whole film on a \
                 sixty-second clip and nine minutes of walking backwards on a ten-minute one"
        );
        assert_eq!(
            path,
            PathBuf::from("film.mkv"),
            "the rewind is a relaunch, so the file has to survive in the record: taking a path \
                 and dropping it is a loop that can be timed but never taken"
        );
        assert_eq!(
            content,
            (10, 20, 410, 320),
            "and the box the player's window fills, because the window is another program's and \
                 the replacement has to be told where to be put rather than laid out by this app"
        );
    }
}

/// `video_loop_action` ORDER: `!playing` -> `Held` first refusal, even when looping is on — a held
/// film a tick from its end must not be rewound underneath the hand. `video_loop_tick` rebases the
/// clock on `Held` (`from = position()`, `at = now`), else a minute-long hold near the end reads
/// as past its end on release and wraps on the next tick (same fix as
/// `src/ui/preview_window/pin_model.rs::PinTransport::released`).
#[test]
fn a_held_film_is_neither_begun_again_nor_left_with_a_clock_that_ran_on() {
    let looped = VideoLoop {
        pid: 1,
        path: PathBuf::from("film.mkv"),
        content: (10, 20, 410, 320),
        from: 7.95,
        duration: Some(8.0),
        at: Instant::now() - Duration::from_millis(95),
    };

    assert!(
        matches!(
            video_loop_action(&looped, false, true),
            VideoLoopAction::Held
        ),
        "a film a twentieth of a second from its end, held, must not be begun again underneath \
             the hand holding it: the hold is the user's, and a loop that ignores it is a loop that \
             undoes it"
    );

    assert!(
        matches!(
            video_loop_action(&looped, true, true),
            VideoLoopAction::Rewind { .. }
        ),
        "and the very same film playing *is* due, so the refusal above is about the hold and not \
             about a decision that always says no"
    );
}

/// `video_loop_action` with `loops == false` -> `CarryOn`, whatever the clock says: the pin's
/// `End of File` mode (or the hover loop switch) is asked live at the tick, never stored in the
/// record.
///
/// WHY live (`pin_video_loops`): the record is made where a player begins — mpv is begun once by
/// the hover and kept when pinned — so a film the hover looped must be left alone once a pin's
/// mode says so, and a film the pin loops must wrap even if the hover did not.
#[test]
fn a_film_the_jump_does_not_loop_is_left_to_its_own_end() {
    let looped = VideoLoop {
        pid: 1,
        path: PathBuf::from("film.mkv"),
        content: (10, 20, 410, 320),
        from: 7.95,
        duration: Some(8.0),
        at: Instant::now() - Duration::from_millis(95),
    };

    assert!(
        matches!(
            video_loop_action(&looped, true, false),
            VideoLoopAction::CarryOn
        ),
        "a film within a tenth of a second of its end, whose own jump is a step or off, is left \
         where it is: beginning it again would undo the jump the film on screen is played under"
    );
}

/// `dimensions::video_sidecar` returns the cached `VideoGeometry::sidecar` verbatim. The folder
/// holds the file here, but the walk that finds it is `video_launch::sidecar_for` (tested in its
/// own module); this only asserts the reader half — the probe's held answer is the launch's, with
/// no second folder read.
#[test]
fn a_probed_film_whose_folder_holds_a_sidecar_is_answered_with_that_path() {
    let dir = std::env::temp_dir().join(format!("sidecar-held-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let video = dir.join("episode.mkv");
    std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
    let sidecar = dir.join("episode.en.srt");
    std::fs::write(&sidecar, b"1\n").expect("a stand-in sidecar is writable");

    probed_as(&video, measured_with(Some(sidecar.clone())));

    assert_eq!(
        video_sidecar(&video),
        Some(sidecar),
        "the sidecar the probe found beside the film is what the launch is handed, so the hover \
         draws the words without walking the folder a second time"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// A probed film whose folder holds no sidecar caches `sidecar: None`; `video_sidecar` answers
/// `None` without re-reading the folder.
#[test]
fn a_probed_film_whose_folder_holds_no_sidecar_is_answered_with_nothing() {
    let dir = std::env::temp_dir().join(format!("sidecar-none-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let video = dir.join("episode.mkv");
    std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");

    probed_as(&video, measured_with(None));

    assert_eq!(
        video_sidecar(&video),
        None,
        "a film beside no subtitle file is a film with no external subtitles, and the embedded \
         tracks below that are what it is drawn with"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `video_sidecar` must answer from the cached geometry, not from the folder: the cache is seeded
/// with a sidecar path that does not exist on disk (answer and folder made to disagree), so a
/// reader that walked the folder would find nothing. Two reads both return the cached path.
///
/// WHY: the folder `read_dir` (`video_launch::sidecar_for`) was paid again by every seek, resize,
/// volume change and track change before it moved into the probe.
#[test]
fn the_sidecar_is_the_probes_held_answer_rather_than_a_walk_of_the_folder() {
    let dir = std::env::temp_dir().join(format!("sidecar-held-once-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let video = dir.join("episode.mkv");
    std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");

    // Cached sidecar path deliberately absent from the folder: the only way to catch a reader that
    // re-walks it.
    let cached = dir.join("episode.en.srt");
    probed_as(&video, measured_with(Some(cached.clone())));

    assert!(
        std::fs::metadata(&cached).is_err(),
        "the premise of this test is that the folder holds no sidecar at all — if one is written \
         there, a reader that walks the folder passes this and the test says nothing"
    );

    for reading in 0..2 {
        assert_eq!(
            video_sidecar(&video),
            Some(cached.clone()),
            "reading {reading}: what comes back is the answer the probe left, not what is in the \
             folder now — which is the difference between one walk per file version and one per \
             launch, and a launch is what every seek and resize begins"
        );
    }

    let _ = std::fs::remove_dir_all(&dir);
}

/// `video_launch::subtitle_filter` precedence: present sidecar > present copied track > `None`.
///
/// The filter names the sidecar file with no `si=`: a sidecar is one whole subtitle stream, so the
/// embedded track that would otherwise have been selected is not named at all.
#[test]
fn a_sidecar_beside_a_subtitled_film_is_drawn_in_preference_to_its_own_tracks() {
    let dir = std::env::temp_dir().join(format!("sidecar-wins-{}", std::process::id()));
    std::fs::create_dir_all(&dir).expect("the scratch folder for this test is creatable");
    let video = dir.join("episode.mkv");
    std::fs::write(&video, b"stand-in").expect("a stand-in file is writable");
    let sidecar = dir.join("episode.srt");
    std::fs::write(&sidecar, b"1\n").expect("a stand-in sidecar is writable");

    // Two embedded subtitle streams plus a sidecar: both sources present, the case where they
    // could be confused.
    probed_as(
        &video,
        ProbedGeometry::Measured(VideoGeometry {
            subtitles: SubtitleStreams { count: 2, first: 1 },
            ..measured_carrying(Some(sidecar.clone()))
        }),
    );

    let filter = video_launch::subtitle_filter(video_sidecar(&video).as_deref(), None, Some(1))
        .expect("a film with both sources has a filter to draw one of them with");

    assert!(
        filter.contains("episode.srt"),
        "the sidecar is the answer the probe held and the one every tool on this machine reads, so \
         it is what has to be drawn even where the file carries tracks of its own: {filter}"
    );
    assert!(
        !filter.contains("si="),
        "and no track is named for it: a sidecar carries no streams of its own, the whole of that \
         file is the subtitle — so the second embedded track is simply not this one: {filter}"
    );

    let _ = std::fs::remove_dir_all(&dir);
}

/// `src/readers/video_player/playback.rs::displayed_shape` contract: `n > d` stretches width,
/// `n < d` stretches height (round half up, `max(1)`); `n == d`, zero size or zero aspect returns
/// the input unchanged. UNIT: pixels; the displayed shape is the preview box and both players'
/// surface size.
#[test]
fn the_displayed_shape_of_a_frame_is_its_own_shape_corrected_by_its_pixel() {
    assert_eq!(
        video_player::displayed_shape(1080, 1080, (9, 16)),
        (1080, 1920),
        "a 1080 x 1080 frame shown through a 9:16 pixel is a 9:16 portrait picture, which is the \
         shape the file is displayed at and therefore the shape its box is placed at"
    );
    assert_eq!(
        video_player::displayed_shape(720, 480, (64, 45)),
        (1024, 480),
        "and a DVD's frame is shown wider than it holds: 720 x 480 through 64:45 is 1024 x 480, \
         rounded half up rather than truncated"
    );
    assert_eq!(
        video_player::displayed_shape(1920, 1080, (1, 1)),
        (1920, 1080),
        "a square pixel is the frame it is in, which is what every ordinary file answers"
    );
    assert_eq!(
        video_player::displayed_shape(1920, 1080, (0, 1)),
        (1920, 1080),
        "and a ratio of no width is a ratio the file never stated, not a shape of nothing"
    );
    assert_eq!(
        video_player::displayed_shape(0, 1080, (9, 16)),
        (0, 1080),
        "and a frame with an axis of nothing is left as it is rather than grown out of a pane"
    );
}

/// `parse_pixel_aspect` reads `sample_aspect_ratio` off the first video stream only — non-video
/// streams print `N/A`, which must neither become the ratio nor erase the picture's own — while
/// `parse_video_picture` returns the raw frame pair; `video_player::displayed_shape` joins them.
///
/// Real FFprobe capture: a 1080 x 1080 film with `sample_aspect_ratio=9:16`, audio and subtitle
/// streams after the picture.
#[test]
fn an_anamorphic_file_answers_the_pixel_shape_of_its_first_picture() {
    let probe = "index=0\n\
                 codec_type=video\n\
                 codec_name=h264\n\
                 width=1080\n\
                 height=1080\n\
                 sample_aspect_ratio=9:16\n\
                 DISPOSITION:default=1\n\
                 index=1\n\
                 codec_type=audio\n\
                 codec_name=aac\n\
                 sample_aspect_ratio=N/A\n\
                 DISPOSITION:default=1\n\
                 index=2\n\
                 codec_type=subtitle\n\
                 codec_name=subrip\n\
                 width=N/A\n\
                 height=N/A\n\
                 sample_aspect_ratio=N/A\n\
                 DISPOSITION:default=0\n\
                 duration=1440.500000\n";

    assert_eq!(
        parse_video_picture(probe),
        Some((1080, 1080, Some(1440.5))),
        "the frame pair is the picture's own and is left as the file holds it: the displayed shape \
         is worked out from this pair and the ratio rather than stored in place of it"
    );
    assert_eq!(
        parse_pixel_aspect(probe),
        Some((9, 16)),
        "and the ratio is the first video stream's, the `N/A`s the streams after it print neither \
         becoming a ratio nor erasing the one that was there"
    );
    assert_eq!(
        video_player::displayed_shape(1080, 1080, (9, 16)),
        (1080, 1920),
        "which together are the portrait shape the film is displayed at"
    );

    // Square pixels (`1:1`): frame pair is the shape, ratio changes nothing.
    let square = "index=0\n\
                  codec_type=video\n\
                  codec_name=h264\n\
                  width=1920\n\
                  height=1080\n\
                  sample_aspect_ratio=1:1\n\
                  DISPOSITION:default=1\n\
                  duration=90.000000\n";

    assert_eq!(
        parse_video_picture(square),
        Some((1920, 1080, Some(90.0))),
        "a square-pixel film is its own frame"
    );
    assert_eq!(
        parse_pixel_aspect(square),
        Some((1, 1)),
        "and says so, which is the same answer as saying nothing"
    );
    assert_eq!(
        video_player::displayed_shape(1920, 1080, (1, 1)),
        (1920, 1080),
        "so nothing about a normal file's preview changes"
    );

    // Unstated ratio or `0:n` -> `None`; `probe_video_header` defaults `None` to `(1, 1)` (square
    // pixel), never to its own shape.
    assert_eq!(
        parse_pixel_aspect("codec_type=video\nwidth=640\nheight=480\n"),
        None,
        "a header that never stated a ratio states nothing, which the caller reads as 1:1"
    );
    assert_eq!(
        parse_pixel_aspect("codec_type=video\nsample_aspect_ratio=0:1\n"),
        None,
        "and a pixel of no width is not a shape either"
    );
}
