//! A pinned picture that plays: the bar it draws, the frames its track names, and the pace its
//! own button sets.

use super::*;

/// The kinds a bar with a track of frames is drawn for, and the ones it is not: a picture that
/// plays carries one, and a held sequence this app hands to the engine — a HEIF or an AVIF, or
/// an animated JXL, none of which is decoded frame by frame here — does not.
#[test]
fn only_the_pictures_this_app_decodes_itself_carry_a_bar_of_frames() {
    for kind in [
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
    ] {
        assert!(pin_transport_kind(Some(kind)), "{kind:?} carries a bar");
        assert!(
            is_played_picture(Some(kind)),
            "{kind:?} is the app's own frames"
        );
        assert!(
            !pin_transport_live(Some(kind)),
            "{kind:?} has no player behind it, so its button is not drawn"
        );
    }

    for kind in [MediaType::AnimatedHeif, MediaType::AnimatedJxl] {
        assert!(!is_played_picture(Some(kind)), "{kind:?} is the engine's");
    }

    // A film keeps its own bar and its own button, and a picture, a page and a sound carry none.
    assert!(pin_transport_live(Some(MediaType::Video)));
    assert!(pin_transport_live(Some(MediaType::NativeVideo)));
    assert!(!pin_transport_kind(Some(MediaType::Audio)));
    assert!(!pin_transport_kind(Some(MediaType::StaticImage)));
    assert!(!pin_transport_kind(None));
}

/// A picture that plays is pinned with the two things its bar is drawn from read off its own
/// frames: how long its run is, and the pace it keeps.
#[test]
fn a_pinned_picture_takes_its_length_and_its_pace_from_its_own_frames() {
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.transport_bar = true;
    pin.transport_animated = true;
    pin.fps = PinFps {
        detected: 12.5,
        wanted: None,
        ..PinFps::default()
    };
    pin.transport = PinTransport {
        duration: Some(2.4),
        ..PinTransport::default()
    };

    assert_eq!(
        pin.fps.pace(),
        13,
        "the pace the slider opens at is the file's own, in whole frames a second"
    );
    assert_eq!(
        pin_duration(&pin.transport),
        Some(2.4),
        "and its length is the run of its own frames"
    );

    // A hand that moved the slider is the pace the picture plays at, and the file's own is what is
    // under it — a picture put back to its own pace on every scrub would be a slider that snapped.
    pin.fps.wanted = Some(30);
    assert_eq!(pin.fps.pace(), 30);
}

/// The pace a hand asks for scales every frame's own delay rather than replacing it: a picture paced
/// at twice its own rate halves every delay, and one paced at half of it doubles them, so the
/// relationship between the frames stays where the file's author put it.
#[test]
fn the_pace_a_hand_asks_for_scales_every_delay_the_file_gives() {
    let mut playback = AnimationPlayback {
        detected: 10.0,
        wanted: None,
    };

    assert_eq!(
        playback.delay_scale(),
        1.0,
        "a picture nobody has touched plays at its own pace"
    );
    assert_eq!(
        effective_frame_delay_ms(&MediaType::AnimatedGif, 100, playback),
        100
    );

    playback.wanted = Some(20);
    assert!(
        (playback.delay_scale() - 0.5).abs() < 0.001,
        "twice the file's own pace is half of every wait"
    );
    assert_eq!(
        effective_frame_delay_ms(&MediaType::AnimatedGif, 100, playback),
        50
    );
    assert_eq!(
        effective_frame_delay_ms(&MediaType::AnimatedGif, 200, playback),
        100,
        "and a frame authored to wait twice as long still waits twice as long"
    );

    playback.wanted = Some(5);
    assert_eq!(
        effective_frame_delay_ms(&MediaType::AnimatedGif, 100, playback),
        200,
        "half the pace is twice the wait"
    );

    // And a picture whose own pace was never read — a file whose container could not be walked —
    // plays at the delays it was given, whatever a hand asked for: a pace has no base to scale
    // against, and a guessed base would be a picture played at a rate nobody chose.
    let unknown = AnimationPlayback {
        detected: 0.0,
        wanted: Some(30),
    };
    assert_eq!(unknown.delay_scale(), 1.0);
    assert_eq!(
        effective_frame_delay_ms(&MediaType::AnimatedGif, 100, unknown),
        100
    );
}

/// The frame a share of the bar names is a place in the file rather than a second of a player.
#[test]
fn a_share_of_the_track_names_a_frame_of_the_file() {
    let two_frames = crate::formats::animation_frames::FrameTimeline::of_delays(&[100, 100]);

    assert_eq!(two_frames.frames(), 2);
    assert_eq!(
        two_frames.index_at_share(0.0),
        0,
        "the bar's start is the first"
    );
    assert_eq!(two_frames.index_at_share(0.5), 1, "half way is the second");
    assert_eq!(two_frames.index_at_share(1.0), 1, "and its end is the last");

    // A run of a single frame is not one a track can be dragged along, which is what the press's
    // own gate refuses (see `pin_frame_share`).
    let one_frame = crate::formats::animation_frames::FrameTimeline::of_delays(&[100]);
    assert_eq!(one_frame.frames(), 1);
    assert_eq!(one_frame.index_at_share(1.0), 0);
}

/// **A hand on the track paints the frame it named and never replaces the media**: a frame the
/// scrub holds is shown beside the run in hand rather than in place of it, so the playhead the
/// picture plays from stays where the file left it — and a release drops the frame it was shown
/// and plays on from the nearest frame the file has given it (see `show_the_frame_of` and
/// `settle_the_picture_on`).
#[test]
fn a_hand_on_the_track_paints_the_frame_it_named_without_replacing_the_media() {
    // The media and the runs beside it are one set for the whole process, so the tests that stand
    // their own media in it take the room to themselves (see `the_room_to_itself`).
    let _room = the_room_to_itself();
    let folder = std::env::temp_dir().join("pin-scrub-shown-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("run.gif");
    std::fs::write(&path, b"GIF89a").expect("a fixture file");

    let a_run = |indices: &[usize]| {
        let frame = |file_index: usize| {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = file_index;
            Arc::new(frame)
        };
        let mut media = static_image_media(frame(indices[0]), MediaType::AnimatedGif);
        media.frames = indices.iter().copied().map(frame).collect();
        media
    };
    let stand = |media: MediaData| {
        *CURRENT_MEDIA.lock().expect("the media's lock") = Some(media);
    };
    let playhead = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.current_frame_of_file())
        })
    };
    let shown = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().and_then(|media| {
                media
                    .shown_for_the_hand
                    .as_ref()
                    .map(|frame| frame.file_index)
            })
        })
    };
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    pin_scrub::forget();

    // A frame of the run in hand is a playhead put down on it, which is the cheapest answer there
    // is and the one place a hand moves the picture itself.
    stand(a_run(&[40, 41, 42]));
    assert!(show_the_frame_of(&path, 41), "a frame of the run in hand");
    assert_eq!(playhead(), Some(41), "and the playhead is on it");
    assert_eq!(shown(), None, "with no frame painted beside the run");

    // A frame this pin decoded before is that frame *shown*, and the media is untouched: the run
    // of the file is not walked again for a place this pin has already been, and the playhead the
    // picture plays from stays where it was.
    pin_scrub::remember(&path, &a_run(&[10, 11, 12]).frames);
    stand(a_run(&[40, 41, 42]));
    assert!(
        show_the_frame_of(&path, 11),
        "a frame the scrub holds is a frame shown"
    );
    assert_eq!(shown(), Some(11), "and it is the frame painted");
    assert_eq!(
        playhead(),
        Some(40),
        "while the playhead the picture plays from is left where the file had it"
    );
    assert_eq!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.frames.len())),
        Some(3),
        "and the run in hand is the whole of what the media holds"
    );

    // And a frame nothing at all holds is the nearest frame of the run in hand, which is the one
    // place a hand moves the picture itself: there is nothing to paint beside it, so the playhead is
    // put down where the file has got to and the caller is told the exact frame is not there yet.
    pin_scrub::forget();
    stand(a_run(&[40, 41, 42]));
    assert!(
        !show_the_frame_of(&path, 300),
        "a frame neither the run nor the scrub holds is not shown"
    );
    assert_eq!(shown(), None, "with nothing painted beside the run");
    assert_eq!(
        playhead(),
        Some(42),
        "the picture is taken to the nearest frame that is here instead"
    );

    assert!(
        !show_the_frame_of(&path, 5),
        "and a place nothing holds is answered the same way"
    );
    assert_eq!(shown(), None);
    assert_eq!(playhead(), Some(40), "the nearest frame of the run");

    // **A release settles on the frame in hand**: the frame painted beside the run is dropped, and
    // the playhead goes to the nearest frame the file has given the picture — nothing is decoded,
    // and no media is installed for it.
    settle_the_picture_on(5);
    assert_eq!(shown(), None, "the hand's frame goes with the hand");
    assert_eq!(
        playhead(),
        Some(40),
        "and the picture plays on from the nearest frame it holds"
    );

    pin_scrub::forget();
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **A picture the button at the start of its bar holds stands on the frame it was held on**, and
/// letting go plays on from that frame rather than from where its own clock had got to: the walk
/// is not asked to move a held picture at all, and the catch-up a late playhead is given is not
/// run on through the frames a hold lasted (see `hold_the_picture_itself` and `advance_frame`).
#[test]
fn a_picture_held_by_its_button_stands_on_its_frame_and_plays_on_from_it() {
    let frames = |delays: &[u32]| {
        let media = MediaData {
            frames: delays
                .iter()
                .map(|delay| Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, *delay)))
                .collect(),
            shared_frames: None,
            all_frames_loaded: Some(Arc::new(AtomicBool::new(true))),
            known_total_frames: None,
            current_frame: 0,
            last_frame_time: Instant::now(),
            media_type: MediaType::AnimatedGif,
            stream_cancel: None,
            video_process: None,
            loading_start: None,
            text_state: None,
            audio_scale: None,
            animation: AnimationPlayback {
                detected: 60.0,
                wanted: None,
            },
            paused: false,
            shown_for_the_hand: None,
        };
        media
    };

    let mut media = frames(&[16, 16, 16, 16]);

    // Held: the walk leaves it where it is, however long the hold lasts.
    media.paused = true;
    media.last_frame_time = Instant::now() - Duration::from_secs(5);
    assert!(
        !media.advance_frame(),
        "a picture a hand paused does not move"
    );
    assert_eq!(media.current_frame, 0, "and stands where it was held");

    // Let go: it plays on from that frame rather than running through the ones a hold would have
    // played, which is what re-basing the clock on the release is for.
    media.paused = false;
    media.last_frame_time = Instant::now() - Duration::from_millis(20);
    assert!(media.advance_frame(), "and one nobody holds plays on");
    assert_eq!(
        media.current_frame, 1,
        "one frame past the one it was held on rather than the whole run"
    );
}

/// **A run that has played to its end wraps round to its own first frame**, which is the loop a
/// picture that fits the pin's budget plays for as long as it is up: the run is held whole, plays
/// from beginning to end, and starts again at the frame the file's order starts at — never at the
/// frame after the one it happened to end on (see `MediaData::advance_frame`).
#[test]
fn a_run_that_has_played_to_its_end_wraps_round_to_its_own_first_frame() {
    let a_run = |indices: &[usize]| {
        let frame = |file_index: usize| {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = file_index;
            Arc::new(frame)
        };
        let mut media = static_image_media(frame(indices[0]), MediaType::AnimatedGif);
        media.frames = indices.iter().copied().map(frame).collect();
        media.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
        media
    };
    // The clock owes one frame and not a stretch of them: a playhead left late is caught up through
    // several frames at once, and what wraps is the one it lands on (see `advance_frame`).
    let a_frame_later = |media: &mut MediaData| {
        media.last_frame_time = Instant::now() - Duration::from_millis(100);
        assert!(media.advance_frame(), "a run at its end plays on");
    };

    // A run the file's own order: it starts again at the frame the file begins with.
    let mut media = a_run(&[0, 1, 2, 3]);
    media.current_frame = 3;
    a_frame_later(&mut media);
    assert_eq!(
        media.current_frame_of_file(),
        Some(0),
        "the picture starts again at the frame the file begins with"
    );

    // A run whose places are not the file's first ones — a decode begun part-way through the file
    // answers its tail and then its head — starts again at its own first place, so the whole of it
    // plays round: its head is not replayed on its own, which is the boomerang a wrap onto the
    // frame carrying `0` used to leave the picture in.
    let mut media = a_run(&[180, 181, 0, 1]);
    media.current_frame = 3;
    let mut played = Vec::new();
    for _ in 0..5 {
        a_frame_later(&mut media);
        played.push(media.current_frame_of_file().expect("a frame of the run"));
    }
    assert_eq!(
        played,
        vec![180, 181, 0, 1, 180],
        "every place of the run in its own order, round and round rather than its head alone"
    );
}

/// **A run whose head was never delivered holds its last frame instead of replaying its own tail**,
/// which is the cycle a cancelled head pass used to turn into: the run holds the file's tail and no
/// frame carrying `0`, so there is no start to wrap to and nothing wraps (see `advance_frame`).
#[test]
fn a_run_whose_head_was_never_delivered_holds_its_last_frame_instead_of_replaying_it() {
    let mut media = static_image_media(
        {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = 180;
            Arc::new(frame)
        },
        MediaType::AnimatedGif,
    );
    media.frames = (180..200)
        .map(|file_index| {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = file_index;
            Arc::new(frame)
        })
        .collect();
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
    media.current_frame = media.frames.len() - 1;
    media.last_frame_time = Instant::now() - Duration::from_millis(500);

    assert!(
        !media.advance_frame(),
        "a run with no start holds where it is"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(199),
        "the last frame of the tail is the frame it holds"
    );

    // And it holds it however long it is asked again: nothing here walks the tail round.
    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(!media.advance_frame());
    assert_eq!(media.current_frame_of_file(), Some(199));
}

/// **A run whose stream was cancelled holds its last frame as well**, which is the shape the fault
/// took: a decode begun at a place answered the file's tail, its head pass was stopped part-way, and
/// the flag the decoder leaves behind on its way out says the file is fully loaded — so the walk
/// takes the wrap arm with a run that holds no head at all (see `cancel_background_work` and
/// `MediaData::frame_of_file_start`).
#[test]
fn a_run_whose_stream_was_cancelled_holds_its_last_frame_and_never_returns_to_its_tail() {
    let mut media = static_image_media(
        {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = 180;
            Arc::new(frame)
        },
        MediaType::AnimatedGif,
    );
    media.frames = (180..200)
        .map(|file_index| {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = file_index;
            Arc::new(frame)
        })
        .collect();
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        // The thread has left without decoding the file whole: the flag the decoder writes as it
        // goes says the file is not all in hand (see `load_animated_gif`).
        finished: true,
        total_frames: None,
    })));
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    media.stream_cancel = Some(Arc::new(AtomicBool::new(false)));
    media.current_frame = media.frames.len() - 1;
    media.last_frame_time = Instant::now() - Duration::from_millis(500);

    media.cancel_background_work();

    assert!(
        !media.advance_frame(),
        "a run whose head pass was cancelled holds where it is"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(199),
        "on the last frame of the tail, and never back at its first"
    );

    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(!media.advance_frame());
    assert_eq!(
        media.current_frame_of_file(),
        Some(199),
        "so the frames the picture would have cycled through are not played again"
    );
}

/// **A pinned picture's held run is its own budget, and a hover keeps the constant**: the room a
/// release gives frames back in is the tray's `Performance → Memory → Animated Image` for a picture
/// that has been pinned — which is what lets the player hold a run whole and serve a drag from it —
/// and the module's constant for a hover, which is never dragged (see `MediaData::retained_room`).
#[test]
fn a_pinned_pictures_retained_room_is_its_own_budget_and_a_hover_keeps_the_constant() {
    // The room is this test's while it stands a pin, as it is every other test's that does (see
    // `the_room_to_itself`): the pin a neighbour's test would read here is the budget of a room this
    // one has just changed.
    let _room = the_room_to_itself();
    let a_picture = |kind: MediaType| {
        static_image_media(Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)), kind)
    };
    let budget = crate::config::config::animated_webp_budget_bytes();
    let previous_pin = take_pin_for_a_test();

    // A hover: a picture that plays, held to the constant every hover's animation is held to.
    assert_eq!(
        a_picture(MediaType::AnimatedGif).retained_room(),
        ANIMATION_RETAINED_BYTES,
        "a hover's run keeps the constant it always had"
    );

    // A pin: the same picture, held to the budget the tray's own row names.
    let mut pin = overlay_pin((100, 100, 400, 340), PinChrome::always());
    pin.path = std::env::temp_dir()
        .join("pin-index-tests")
        .join("run.webp");
    stand_pin(Some(pin));
    assert_eq!(
        a_picture(MediaType::AnimatedWebP).retained_room(),
        budget,
        "a pinned picture's room is the budget set for it"
    );
    assert_eq!(
        a_picture(MediaType::AnimatedGif).retained_room(),
        budget,
        "whatever kind of run it is"
    );
    stand_pin(None);

    // And a still is a picture that does not play: it is held whole either way, so its room is
    // the constant and never the budget of a run it does not have.
    assert_eq!(
        a_picture(MediaType::StaticImage).retained_room(),
        ANIMATION_RETAINED_BYTES
    );

    stand_pin(previous_pin);
}

/// **A release seeks after a resize, and it seeks exactly, whether or not the file has finished
/// streaming into the run.** A box change leaves the whole of the run the pin was playing, with the
/// frames its own decode answers with taking their places in it (see `keep_animation_place`), so the
/// place a hand lets go on is a frame the run holds — and a release that left the playhead alone
/// while the stream was still filling left the picture playing on from wherever the resize had put
/// it, which is a release that sought nowhere at all.
#[test]
fn a_release_after_a_resize_seeks_to_the_frame_the_hand_left() {
    // The media is one slot for the whole process, so the tests that stand their own in it take the
    // room to themselves (see `the_room_to_itself`).
    let _room = the_room_to_itself();
    let frame = |file_index: usize, side: u32| {
        let mut frame = ImageFrame::new(vec![0u8; 4], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // The run the box change left: the file's places, the frame the pin was on drawn at the box the
    // window is now, and a stream still filling the rest of it.
    let mut media = static_image_media(frame(140, 8), MediaType::AnimatedGif);
    media.frames = (0..300).map(|index| frame(index, 4)).collect();
    media.frames[140] = frame(140, 8);
    media.current_frame = 140;
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    settle_the_picture_on(300 - 1);
    let landed = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media.as_ref().map(|media| {
            (
                media.current_frame_of_file(),
                media.current_width(),
                media.shown_for_the_hand.is_some(),
            )
        })
    });
    assert_eq!(
        landed,
        Some((Some(300 - 1), 4, false)),
        "the place the hand let go on is the place the picture carries on from, and nothing is \
         painted beside the media any longer"
    );

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **And a hand that names a place mid-drag is shown that place as soon as the run holds it**, rather
/// than only once the whole of the file has streamed into the run: the decode a box change asks for
/// is answered a frame at a time, and every place the file has is a place the run the resize left
/// still holds (see `show_the_frame_of`).
#[test]
fn a_hand_on_the_track_is_shown_the_place_it_names_while_the_stream_is_still_filling() {
    // The media is one slot for the whole process, so the tests that stand their own in it take the
    // room to themselves (see `the_room_to_itself`).
    let _room = the_room_to_itself();
    let frame = |file_index: usize, side: u32| {
        let mut frame = ImageFrame::new(vec![0u8; 4], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut media = static_image_media(frame(140, 8), MediaType::AnimatedGif);
    media.frames = (0..300).map(|index| frame(index, 4)).collect();
    media.frames[140] = frame(140, 8);
    media.current_frame = 140;
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    let path = std::env::temp_dir()
        .join("pin-scrub-shown-tests")
        .join("run.gif");
    std::fs::create_dir_all(path.parent().expect("a folder")).expect("a fixture folder");
    std::fs::write(&path, b"GIF89a").expect("a fixture file");
    pin_scrub::forget();
    pin_index::forget();

    let shown = |target: usize| {
        let exact = show_the_frame_of(&path, target);
        let answer = CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.current_frame_of_file(),
                    media.current_frame().map(|frame| frame.file_index),
                    media
                        .shown_for_the_hand
                        .as_ref()
                        .map(|frame| frame.file_index),
                )
            })
        });
        (exact, answer)
    };

    assert_eq!(
        shown(10),
        (true, Some((Some(10), Some(10), None))),
        "a place the run holds is the playhead put down on it, without waiting for the rest of the \
         file"
    );
    assert_eq!(
        shown(200),
        (true, Some((Some(200), Some(200), None))),
        "and one from the far end of the file, which the stream has not reached yet"
    );

    pin_scrub::forget();
    pin_index::forget();
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **A decode that ended short of the file is not the file**, and the three answers it feeds are
/// three different facts: the thread is gone (so nothing is streaming and no spinner turns for it),
/// the file is *not* in hand whole (so the playhead has no start to wrap to), and the run the pin
/// holds is one it cannot play as it stands (see `MediaData::stream_has_finished`,
/// `is_fully_loaded` and `run_stopped_short`).
#[test]
fn a_decode_that_ended_short_stops_streaming_without_the_file_being_whole() {
    let mut media = static_image_media(
        {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = 180;
            Arc::new(frame)
        },
        MediaType::AnimatedGif,
    );
    media.frames = (180..200)
        .map(|file_index| {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = file_index;
            Arc::new(frame)
        })
        .collect();
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    // A pass still running: the thread has not left, and the file it is filling is a picture that
    // plays as it always did.
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    assert!(
        media.is_streaming(),
        "a decode whose thread is running is a stream"
    );
    assert!(
        !media.run_stopped_short(),
        "and one that has not stopped short"
    );

    // The pass is cancelled on its way out — the thread leaves without the whole file ever arriving.
    // The run is short of the file, and the player must not read the thread's end as "all frames
    // loaded": that lie is what a run of the file's tail wrapped round to its own first frame for.
    if let Some(shared) = media.shared_frames.as_ref() {
        if let Ok(mut streamed) = shared.lock() {
            streamed.finished = true;
        }
    }
    media.cancel_background_work();

    assert!(
        !media.is_fully_loaded(),
        "a cancelled pass never says the file is in hand whole"
    );
    assert!(
        !media.is_streaming(),
        "but a thread that has left is a picture that has stopped waiting for frames"
    );
    assert!(
        !media.should_draw_streaming_overlay(),
        "so no spinner is left turning over it"
    );
    assert!(
        media.run_stopped_short(),
        "and the run the pin is holding is one it cannot play as it stands"
    );
}

/// **A picture a pin takes up from its hover is decoded again only where the hover left it short**:
/// a decode that stopped, one that gave frames back under the hover's smaller room, and a frame too
/// small for the band the pin draws it in. A run that is none of those is the picture the pin would
/// decode for itself, and a second decode of it is the same frames paid for twice.
#[test]
fn a_pinned_picture_asks_for_its_own_run_only_where_the_hover_left_it_short() {
    // A run whose decode stopped short, whatever size its frames are.
    assert!(
        a_pinned_picture_needs_its_own_run((400, 300), (400, 300), true, false),
        "a decode that ended without the file is a run the pin cannot play"
    );
    // A run that gave frames back under the hover's room: the pin's own budget would have kept them.
    assert!(
        a_pinned_picture_needs_its_own_run((400, 300), (400, 300), false, true),
        "a released run is short of the frames the pin's own room would have held"
    );
    // A frame smaller than the band the pin draws the picture in.
    assert!(
        a_pinned_picture_needs_its_own_run((200, 150), (400, 300), false, false),
        "a frame smaller than the band is a picture drawn soft where the file has the pixels"
    );
    // And the healthy, large-enough run: nothing is owed.
    assert!(
        !a_pinned_picture_needs_its_own_run((800, 600), (400, 300), false, false),
        "a run the hover finished at a size that covers the band is the run the pin would decode"
    );
}

/// **A relayout of a picture the pin cannot play as it stands is installed even where its frames are
/// no bigger than the ones in hand.** `adds_nothing` exists to keep a healthy run from being replaced
/// by the same pixels for a box it already covers; a run whose decode stopped short, or one that gave
/// frames back, is not that run — and dropping the answer is a frozen picture the decode was asked
/// for to unfreeze (see `take_pin_relayout`).
#[test]
fn a_relayout_replaces_a_run_that_stopped_short_however_small_its_answer_is() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |side: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-run-that-stopped-short.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The run the hover left: the file's tail, its head pass cancelled, at the band's own size.
    let mut held = static_image_media(frame(400, 180), MediaType::AnimatedGif);
    held.frames = (180..200).map(|index| frame(400, index)).collect();
    held.current_frame = 0;
    held.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    held.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: true,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(held);
    }

    // An answer of exactly the size in hand, which a healthy run's box change is dropped for.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(400, 180), MediaType::AnimatedGif);
    decoded.frames = (180..185).map(|index| frame(400, index)).collect();
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "the answer replaces a run that stopped short, size or no size"
    );

    let (installed_short, installed_frames) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .map(|media| (media.run_stopped_short(), media.frames.len()))
        })
        .unwrap_or((true, 0));
    assert!(
        !installed_short,
        "and what is installed is a run of the file that is whole at the box the pin has"
    );
    assert!(
        installed_frames >= 5,
        "the frames of the answer are the run: {installed_frames}"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A run held at its room with nothing ahead of the playhead still advances**, which is the
/// deadlock two frames as large as the whole room used to be: the window refused to drain a frame it
/// had no room for, and the release was gated behind a frame behind the playhead it did not have — so
/// the picture stood on its last frame while the decoder parked in `await_frame_queue_room` (see
/// `MediaData::sync_shared_frames` and `release_played_frames`).
#[test]
fn two_frames_as_large_as_the_whole_room_still_advance_one_frame_at_a_time() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // A hover's room, which is the smaller of the two: two frames are the whole of it.
    let large_side = ANIMATION_RETAINED_BYTES / 2 + 1;
    let large = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; large_side], 1, 1, 50);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let small = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 50);
        frame.file_index = file_index;
        frame
    };

    let mut media = static_image_media(large(0), MediaType::AnimatedGif);
    media.frames = vec![large(0), large(1)];
    // The playhead stands on the last frame the run holds, which is the frame the deadlock was.
    media.current_frame = 1;
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::from(vec![small(2), small(3)]),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    media.last_frame_time = Instant::now() - Duration::from_millis(60);

    assert!(
        media.retained_room()
            <= media
                .frames
                .iter()
                .map(|frame| frame.pixels.len())
                .sum::<usize>(),
        "the run is already over its room, which is what the deadlock was"
    );
    assert!(
        media.advance_frame(),
        "a playhead with no frame ahead of it still moves"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(2),
        "on the frame the queue has been waiting to hand over"
    );

    // And the next tick goes on from there rather than stalling again.
    media.last_frame_time = Instant::now() - Duration::from_millis(60);
    assert!(media.advance_frame(), "and it goes on moving");
    assert_eq!(
        media.current_frame_of_file(),
        Some(3),
        "through the frames the decoder keeps answering with"
    );
    assert!(
        media.frames_were_released(),
        "having given back the frames behind the playhead to make the room"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// **A media put down stops its stream**, whichever road dropped it: a hover replaced by another, a
/// pin taken down, a load answered for a window that has gone. A decoder left running for a picture
/// nothing draws is a thread parked in `await_frame_queue_room` for the rest of the run (see
/// `MediaData`'s `Drop`).
#[test]
fn a_media_put_down_stops_the_stream_behind_it() {
    let cancel = Arc::new(AtomicBool::new(false));
    let mut media = static_image_media(
        Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 100)),
        MediaType::AnimatedGif,
    );
    media.stream_cancel = Some(Arc::clone(&cancel));

    drop(media);

    assert!(
        cancel.load(Ordering::Acquire),
        "the stop flag a media held is set when the media is dropped"
    );
}

/// **A pin taken up is a pin to the hover's own dismissals.** The middle-click that pins a file is a
/// click on the item — it raises the listing and moves the focus — and every hide the Explorer hook
/// sends behind it would otherwise stop the animation the pin is inheriting, leaving the file frozen
/// on the frame the press landed on (see `PinnedTakeUp` and `requests::hide_preview`).
#[test]
fn a_hovers_dismissal_leaves_a_take_up_in_flight_alone() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let cancel = Arc::new(AtomicBool::new(false));
    let mut media = static_image_media(
        Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 100)),
        MediaType::AnimatedGif,
    );
    media.stream_cancel = Some(Arc::clone(&cancel));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    assert!(
        !pin_window::pin_take_up_in_flight(),
        "no take-up is in flight before one begins"
    );
    {
        let _take_up = pin_window::PinnedTakeUp::begin();
        assert!(
            pin_window::pin_take_up_in_flight(),
            "and the take-up says so for as long as it runs"
        );
        hide_preview();
        assert!(
            !cancel.load(Ordering::Acquire),
            "a hide taken while the pin is being built does not stop the animation it inherits"
        );
    }
    assert!(
        !pin_window::pin_take_up_in_flight(),
        "the take-up lets go of the hover's dismissals when it ends, however it ends"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A capture taken mid-scrub settles the picture where the hand left it.** A scrub abandoned by a
/// lost capture never reaches its release, so the frame painted beside the media and the hold across
/// the playhead would both be left standing — a picture frozen on a frame it was only being shown
/// while the hand was on the track (see `pin_capture_lost` and `settle_the_picture_on`).
#[test]
fn a_capture_taken_mid_scrub_settles_the_picture_where_the_hand_left_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 2, 2, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let mut media = static_image_media(frame(0), MediaType::AnimatedGif);
    media.frames = (0..5).map(frame).collect();
    // The frame the hand was being shown, painted beside the run rather than in it.
    media.shown_for_the_hand = Some(frame(3));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    hold_the_picture_on_its_frame(true);

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.fps.seeking = Some(0.75);
    pin.fps.seeking_frame = Some(3);
    pin.fps.dragging = true;
    stand_pin(Some(pin));

    pin_capture_lost(&a_window_at(content));

    let (shown, place) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.shown_for_the_hand.is_some(),
                    media.current_frame_of_file(),
                )
            })
        })
        .unwrap_or((true, None));
    assert!(
        !shown,
        "the frame painted beside the media goes with the hand that was holding it"
    );
    assert_eq!(
        place,
        Some(3),
        "and the picture plays on from the frame the hand left it on"
    );
    assert!(
        !picture_is_held_on_its_frame(),
        "with the hold let go of, so the picture plays again"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.fps.seeking_frame)),
        Some(None),
        "and the aim of the drag goes with the capture"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A swap lets go of a drag that was aimed at the file it is leaving.** The pin standing until the
/// take-up lands is still the outgoing file's, and its aim is a frame of that file's run: left
/// standing, the incoming file's bar is drawn at — and seeked to — a place the old one named (see
/// `reconcile_swap_take_up`).
#[test]
fn a_swap_lets_go_of_a_drag_aimed_at_the_file_it_is_leaving() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = PathBuf::from("the-file-being-left.gif");
    pin.fps.seeking = Some(0.4);
    pin.fps.seeking_frame = Some(42);
    pin.fps.dragging = true;
    pin.transport.seeking = Some(1.5);
    stand_pin(Some(pin));

    reconcile_swap_take_up();

    let (seeking, seeking_frame, dragging, transport_seeking) = pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                (
                    pin.fps.seeking,
                    pin.fps.seeking_frame,
                    pin.fps.dragging,
                    pin.transport.seeking,
                )
            })
        })
        .unwrap_or((Some(0.5), Some(1), true, Some(2.0)));
    assert_eq!(
        (seeking, seeking_frame, dragging, transport_seeking),
        (None, None, false, None),
        "the drag, its aim and the frame it named are the outgoing file's and go with it"
    );

    stand_pin(previous_pin);
}

/// The place in the file each frame in hand carries, in the order the run holds them.
fn places_of_the_run(media: &MediaData) -> Vec<usize> {
    media.frames.iter().map(|frame| frame.file_index).collect()
}

/// Answer the stream in hand with the given places, as a decoder that has just decoded them does.
fn the_stream_answers(media: &mut MediaData, places: impl IntoIterator<Item = usize>) {
    let shared = media.shared_frames.as_ref().expect("a stream").clone();
    if let Ok(mut streamed) = shared.lock() {
        for place in places {
            let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
            frame.file_index = place;
            streamed.queue.push_back(frame);
        }
    }
    media.sync_shared_frames();
}

/// **A hover's released run taken up into a pin is the file in its own order again**, which is the
/// boomerang a take-up used to leave behind: the hover's room gave the file's head back, the pin
/// merged the tail it inherited with its own resumed decode, and the head the stream answered last
/// was pushed behind that tail — so the playhead had nowhere to go but round the head it happened to
/// end on, for ever (see `keep_animation_place`, `MediaData::sync_shared_frames` and `advance_frame`).
#[test]
fn a_released_hover_taken_up_into_a_pin_plays_the_whole_of_its_file_and_never_loops_its_head() {
    // The media is one slot for the whole process, so this test takes the room to itself (see
    // `the_room_to_itself`).
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // The hover: the file from its 14th place onward, the places before it given back under the room
    // a hover holds its animations to, and a playhead on the file's 15th place.
    let mut hover = static_image_media(frame(14), MediaType::AnimatedGif);
    hover.frames = (14..=25).map(frame).collect();
    hover.current_frame = 1;
    hover.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: true,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(hover);
    }

    // The pin's own decode of the box it now has, begun at the place the pin was at: what it answers
    // is the frames from that place onward, and the run it is put into is the one the hover played.
    let mut resumed = static_image_media(frame(15), MediaType::AnimatedGif);
    resumed.frames = (15..15 + ANIMATION_STARTUP_FRAMES).map(frame).collect();
    resumed.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    let mut media = keep_animation_place(resumed);

    assert_eq!(
        places_of_the_run(&media),
        (14..=25).collect::<Vec<_>>(),
        "the run the pin inherits is the hover's own places, the answer taking the places it names"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(15),
        "and the playhead is where the hover's was"
    );

    // The rest of the file's tail, which is what a decode begun at the 15th place goes on answering.
    the_stream_answers(&mut media, 26..=59);
    assert_eq!(
        media.current_frame_of_file(),
        Some(15),
        "frames arriving after the playhead do not move it"
    );

    // And then the head the hover had given back, which the stream answers last.
    the_stream_answers(&mut media, 0..=13);
    assert_eq!(
        places_of_the_run(&media),
        (0..=59).collect::<Vec<_>>(),
        "the head lands in front of the tail, so the run is the file in its own order rather than the \
         file's tail with its head pushed behind it"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(15),
        "and the playhead is still on the place it was on: the places that arrived before it moved \
         its index and not itself"
    );

    // The decode finished the file, so the run is the file entire and plays round as many times as it
    // is up for.
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
    let mut played = Vec::new();
    for _ in 0..120 {
        media.last_frame_time = Instant::now() - Duration::from_millis(150);
        assert!(media.advance_frame(), "a run this long plays on");
        played.push(media.current_frame_of_file().expect("a frame of the run"));
    }
    assert_eq!(
        played,
        (0..60).cycle().skip(16).take(120).collect::<Vec<_>>(),
        "every place of the file in its own order, twice round: the picture never falls back into \
         playing the head alone"
    );

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **A released run is the file played round out of the decoder's queue**, so a head pass is not one
/// to stop at the place a resumed decode began: the pass that follows begins at the file's first
/// frame, and the head would be delivered a second time before the tail was ever reached — the head
/// played twice over rather than the file once (see the pass rule in `load_animated_gif`).
#[test]
fn a_released_resumed_decode_delivers_the_files_head_and_tail_once_and_in_order() {
    let folder = std::env::temp_dir().join("pin-frames-play-stream-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.gif");
    a_gif_of_places(&path, 20);

    let mut media = load_animated_gif(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        4,
    )
    .expect("a decode begun at the fifth frame of a twenty-frame file is a stream");
    let shared = media.shared_frames.clone().expect("a stream");
    assert_eq!(
        places_of_the_run(&media),
        (4..4 + ANIMATION_STARTUP_FRAMES).collect::<Vec<_>>(),
        "the startup answer is the frames from the place onward"
    );

    // **The decoder parks once its queue is full**, which is the one moment it can be shown a release
    // before the pass it is in ends: the tail is decoded into a queue that is not being taken, and the
    // thread waits there.
    let deadline = Instant::now() + Duration::from_secs(20);
    while Instant::now() < deadline {
        let queued = shared
            .lock()
            .map(|streamed| streamed.queue.len())
            .unwrap_or(0);
        if queued >= ANIMATION_QUEUE_FRAMES {
            break;
        }
        std::thread::sleep(Duration::from_millis(1));
    }
    if let Ok(mut streamed) = shared.lock() {
        assert_eq!(
            streamed.queue.len(),
            ANIMATION_QUEUE_FRAMES,
            "the decode parks on the full queue the tail filled"
        );
        streamed.released = true;
    }

    // The stream owes the file from the frame after the startup answer onward, and then the file's
    // head and its whole of it round again.
    let answered_from = 4 + ANIMATION_STARTUP_FRAMES;
    let mut delivered = Vec::new();
    let deadline = Instant::now() + Duration::from_secs(20);
    while delivered.len() < (20 - answered_from) + 40 && Instant::now() < deadline {
        let want = (20 - answered_from) + 40 - delivered.len();
        if let Ok(mut streamed) = shared.lock() {
            let take = want.min(streamed.queue.len());
            delivered.extend(streamed.queue.drain(..take).map(|frame| frame.file_index));
        }
        std::thread::sleep(Duration::from_millis(1));
    }
    // A released run is decoded round and round for as long as the picture is up, so the stream is
    // stopped rather than waited on.
    media.cancel_background_work();

    assert_eq!(
        delivered,
        (answered_from..20)
            .chain((0..20).cycle().take(40))
            .collect::<Vec<_>>(),
        "the tail the resumed decode began at, and then the file from its first frame through to its \
         end and round again: the head is delivered once, where a head pass stopped at the place the \
         resumed one began delivered it twice before the tail it leads into"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A pass that fails part-way through a file is not the file**, and the three answers the run feeds
/// are three different facts: the thread has left (so nothing is streaming and no spinner turns for
/// it), the file is *not* in hand whole, and the run the pin holds is one it cannot play as it stands
/// (see `MediaData::stream_has_finished`, `is_fully_loaded` and `run_stopped_short`).
#[test]
fn a_pass_that_fails_part_way_through_a_file_never_marks_the_file_whole() {
    let folder = std::env::temp_dir().join("pin-frames-play-broken-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("broken.gif");
    a_gif_of_places(&path, 8);

    // Six bytes off the end is inside the image data of the frame the file ends on: a decoder answers
    // the frames before it and then fails rather than reaching a clean end of file.
    let whole = std::fs::read(&path).expect("the fixture read back");
    std::fs::write(&path, &whole[..whole.len() - 6]).expect("a truncated file");

    let media = load_animated_gif(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("a file whose head decodes is an animation");

    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.stream_has_finished() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    assert!(
        media.stream_has_finished(),
        "the decode leaves the moment its file stops answering"
    );
    assert!(
        !media.is_fully_loaded(),
        "a pass that failed part-way through the file is not the file in hand whole"
    );
    assert!(
        media.run_stopped_short(),
        "and the run the pin is holding is one it cannot play as it stands"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A run that already holds every place of a file plays round before the pass that sharpens the
/// file's head has ended**, which is what a take-up of a hover that decoded the file whole leaves:
/// the frames are the file entire and the pass still running is only redrawing places already in
/// hand. Reading the file as short until that pass ended froze the picture on the file's last frame,
/// with the seekbar a frame shy of its end, until the sharpening finished (see
/// `has_all_file_frames`).
#[test]
fn a_run_of_the_whole_file_wraps_while_its_head_is_still_being_sharpened() {
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let mut media = static_image_media(frame(0), MediaType::AnimatedGif);
    media.frames = (0..12).map(frame).collect();
    media.current_frame = 11;
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    // The resume the take-up asked for reached the end of the file, so its length is known — and the
    // pass that answers the file's head is the one still to run.
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: Some(12),
    })));
    media.last_frame_time = Instant::now() - Duration::from_millis(150);

    assert!(
        !media.is_fully_loaded(),
        "the pass sharpening the run is still running"
    );
    assert!(
        media.has_all_file_frames(),
        "and the run is the whole of the file all the same"
    );
    assert!(
        media.advance_frame(),
        "so the picture plays on rather than holding the file's last frame"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(0),
        "starting again at the frame the file begins with"
    );
}

/// **A warm hover taken up into a pin carries the length of its file with it.** The hover's run is the
/// file entire, so its length is the run's own, and the answer the take-up brings has not read the
/// file to its end yet: without the length the merged run holds every place of the file and still
/// reads as short of it, which is the picture stopped on its last frame until the resume ends (see
/// `keep_animation_place` and `known_frame_count`).
#[test]
fn a_warm_hover_taken_up_into_a_pin_carries_the_length_of_its_file() {
    // The media is one slot for the whole process, so this test takes the room to itself (see
    // `the_room_to_itself`).
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // The hover: the file decoded whole at its own box, so its run is the file and its length is the
    // run's own.
    let mut hover = static_image_media(frame(0), MediaType::AnimatedGif);
    hover.frames = (0..12).map(frame).collect();
    hover.current_frame = 3;
    hover.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(hover);
    }

    // The answer the take-up brings: a decode begun at the place the pin was at, with nothing of the
    // file read to its end yet.
    let mut resumed = static_image_media(frame(3), MediaType::AnimatedGif);
    resumed.frames = (3..3 + ANIMATION_STARTUP_FRAMES).map(frame).collect();
    resumed.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    resumed.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    let mut media = keep_animation_place(resumed);

    assert_eq!(
        places_of_the_run(&media),
        (0..12).collect::<Vec<_>>(),
        "the run is the hover's, the answer taking the places it names"
    );
    assert_eq!(
        media.known_total_frames,
        Some(12),
        "and how long the file is carries with it"
    );
    assert_eq!(
        media.known_frame_count(),
        Some(12),
        "which is the file's length the run is read against"
    );

    media.current_frame = media.frames.len() - 1;
    media.last_frame_time = Instant::now() - Duration::from_millis(150);
    assert!(
        media.advance_frame(),
        "a run of the whole file plays round rather than stopping on its last frame"
    );
    assert_eq!(media.current_frame_of_file(), Some(0));

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **A run of a file nothing has read to its end holds the last frame it has.** A stream still filling
/// is not a place to wrap from: the frames in hand are the file's beginning and the rest of it is
/// still arriving, so wrapping is the picture starting the file over at every tick (see
/// `advance_frame` and `known_frame_count`).
#[test]
fn an_incomplete_stream_holds_its_last_frame_until_the_rest_of_the_file_arrives() {
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let mut media = static_image_media(frame(0), MediaType::AnimatedGif);
    media.frames = (0..=5).map(frame).collect();
    media.current_frame = 5;
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    media.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    media.last_frame_time = Instant::now() - Duration::from_millis(500);

    assert_eq!(
        media.known_frame_count(),
        None,
        "nothing has told the run how long the file is"
    );
    assert!(
        !media.has_all_file_frames(),
        "so the run is not the file, however many frames it holds"
    );
    assert!(
        !media.advance_frame(),
        "and the picture holds the last frame it has"
    );
    assert_eq!(media.current_frame_of_file(), Some(5));

    // And it holds it for as long as the rest of the file is still to come.
    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(!media.advance_frame());
    assert_eq!(media.current_frame_of_file(), Some(5));
}

/// **A run missing the file's head holds its last frame until that head arrives, and then plays the
/// whole of the file round** — even though the pass that sharpens the places between is still to run.
/// A released hover hands a pin the file's tail; the resumed decode says how long the file is; and the
/// places before the tail are what make the run the file, not the sharpening of the places it already
/// holds (see `keep_animation_place`, `has_all_file_frames`).
#[test]
fn a_taken_up_run_missing_its_head_holds_and_then_plays_the_whole_file_round() {
    // The media is one slot for the whole process, so this test takes the room to itself (see
    // `the_room_to_itself`).
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // The hover: the file from its 11th place onward, the places before it given back under the room
    // a hover holds its animations to.
    let mut hover = static_image_media(frame(10), MediaType::AnimatedGif);
    hover.frames = (10..20).map(frame).collect();
    hover.current_frame = 2;
    hover.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    hover.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: true,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(hover);
    }

    // The answer the take-up brings: a decode begun at the place the pin was at.
    let mut resumed = static_image_media(frame(12), MediaType::AnimatedGif);
    resumed.frames = (12..12 + ANIMATION_STARTUP_FRAMES).map(frame).collect();
    resumed.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    resumed.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    let mut media = keep_animation_place(resumed);
    assert_eq!(
        places_of_the_run(&media),
        (10..20).collect::<Vec<_>>(),
        "the run the pin inherits is the hover's own places"
    );

    // The resume reads the file to its end, so the file's length is known — and its head has not been
    // decoded yet, so the run is short of the file by exactly the places before it.
    let shared = media.shared_frames.clone().expect("a stream");
    if let Ok(mut streamed) = shared.lock() {
        streamed.total_frames = Some(20);
    }
    // Nothing is in the queue to take — the resumed pass had answered every frame it pushes before it
    // reached the end — and the length is the media's own all the same.
    media.sync_shared_frames();
    assert_eq!(
        media.known_total_frames,
        Some(20),
        "the length the pass reached is taken by the media, queue or no queue"
    );
    assert_eq!(media.known_frame_count(), Some(20));

    media.current_frame = media.frames.len() - 1;
    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(
        !media.advance_frame(),
        "a run missing the file's head holds its last frame rather than wrapping"
    );
    assert_eq!(media.current_frame_of_file(), Some(19));

    // The head arrives, in the file's own order, and the run is the file entire the moment it does —
    // the pass that sharpens the places between is still to run.
    the_stream_answers(&mut media, 0..=9);
    assert_eq!(
        places_of_the_run(&media),
        (0..20).collect::<Vec<_>>(),
        "the head lands in front of the tail, so the run is the file in its own order"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(19),
        "and the playhead stays on the place it was on"
    );

    // The clock owes one frame and not a stretch of them, which is what the walk catches up through
    // (see `advance_frame`).
    media.last_frame_time = Instant::now() - Duration::from_millis(150);
    assert!(
        media.advance_frame(),
        "the picture plays round as soon as the file is whole in hand"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(0),
        "from the frame the file begins with"
    );

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

/// **A pass that reads a file to its end says how long the file is, and a pass that was stopped short
/// says nothing.** The count is the file's only once every frame of it has been read: a run told the
/// length of a fragment holds it as the whole file and wraps there (see
/// `StreamedFrames::total_frames`).
#[test]
fn a_pass_that_reads_a_file_to_its_end_says_how_long_the_file_is() {
    let folder = std::env::temp_dir().join("pin-frames-play-total-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.gif");
    a_gif_of_places(&path, 8);

    // A decode begun at the file's fifth place: two startup frames in hand, and the two frames after
    // them are the whole of the resumed pass, which runs to the end of the file.
    let mut media = load_animated_gif(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        4,
    )
    .expect("a decode begun part-way through a file is a stream");
    let shared = media.shared_frames.clone().expect("a stream");
    let deadline = Instant::now() + Duration::from_secs(20);
    let total = loop {
        let total = shared
            .lock()
            .ok()
            .and_then(|streamed| streamed.total_frames);
        if total.is_some() || Instant::now() >= deadline {
            break total;
        }
        std::thread::sleep(Duration::from_millis(1));
    };
    media.cancel_background_work();
    assert_eq!(
        total,
        Some(8),
        "the file's own length, read off the pass that reached its end"
    );

    // And a pass that is stopped short of its file never says the file is that long: a file longer
    // than the decoder's queue parks on the frames it has answered, and the count it reached is the
    // count of a fragment.
    let path = folder.join("a-file-longer-than-the-queue.gif");
    a_gif_of_places(&path, 20);
    let mut media = load_animated_gif(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("a file of twenty frames is an animation");
    let shared = media.shared_frames.clone().expect("a stream");
    media.cancel_background_work();
    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.stream_has_finished() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    assert!(
        media.stream_has_finished(),
        "the decoder leaves when it is told to stop"
    );
    assert!(
        !media.is_fully_loaded(),
        "and a stopped pass is not the file in hand whole"
    );
    assert_eq!(
        shared
            .lock()
            .ok()
            .and_then(|streamed| streamed.total_frames),
        None,
        "so it says nothing about how long the file is"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A relayout whose decode has stopped short of the place the pin has played to is put down rather
/// than waited on for ever.** The answer holds the file's tail and nothing will deliver the places
/// between, so holding the relayout is the picture frozen on the frame the box change found it on
/// (see `take_pin_relayout`).
#[test]
fn a_relayout_that_stopped_short_of_the_place_the_pin_played_to_is_put_down() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-run-that-stopped-before-the-playhead.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The picture the pin is showing: the file from its 31st place, playing, with its playhead well
    // past the places the box change's answer has decoded.
    let mut held = static_image_media(frame(30), MediaType::AnimatedGif);
    held.frames = (30..60).map(frame).collect();
    held.current_frame = 4;
    held.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    held.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(held);
    }

    // The answer: a decode begun at the 30th place whose pass stopped part-way, so the frame the pin
    // has played to is one it will never hold.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(30), MediaType::AnimatedGif);
    decoded.frames = (30..33).map(frame).collect();
    decoded.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    decoded.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        // The thread has left without the file: the frames it answered are all there will be.
        finished: true,
        total_frames: None,
    })));
    answer.send(Some(decoded)).ok();
    let cancel = Arc::new(AtomicBool::new(false));
    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::clone(&cancel)),
        answer: answers,
        decoded: None,
    });

    assert!(
        !take_pin_relayout(&mut relayout),
        "no frame is installed over the picture the pin is playing"
    );
    assert!(
        relayout.is_none(),
        "and the relayout is put down rather than held for a place that will never arrive"
    );
    assert!(
        cancel.load(Ordering::Acquire),
        "with the decode nothing is waiting for any more stopped"
    );
    assert_eq!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.frames.len())),
        Some(30),
        "the run the pin was playing is what goes on being drawn"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A decode that finished the whole of a file is installed even where the place the pin has played
/// to is one the file does not have**, which is a file replaced under the pin by a shorter one. Waiting
/// for a place nothing will ever hold is the answer held for ever, on a picture left showing the file
/// that is gone (see `take_pin_relayout`).
#[test]
fn a_whole_file_decode_is_installed_even_where_the_pin_played_past_the_end_of_the_file() {
    // The media is one slot for the whole process, so this test takes the room to itself (see
    // `the_room_to_itself`).
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |side: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-shorter-file-under-the-pin.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The picture the pin is showing: the file it stood on before it was replaced, its playhead past
    // every place the file under it now has.
    let mut held = static_image_media(frame(4, 40), MediaType::AnimatedGif);
    held.frames = (40..48).map(|index| frame(4, index)).collect();
    held.current_frame = 0;
    held.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(held);
    }

    // The answer: the whole of the shorter file, drawn at the box the pin has.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(8, 0), MediaType::AnimatedGif);
    decoded.frames = (0..8).map(|index| frame(8, index)).collect();
    answer.send(Some(decoded)).ok();
    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });

    assert!(
        take_pin_relayout(&mut relayout),
        "a decode of the whole file is the answer whatever place the picture has played to"
    );
    assert!(
        relayout.is_none(),
        "and it is installed rather than held for a place the file does not have"
    );
    assert_eq!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().and_then(|media| media.nearest_frame_to(0)))
            .map(|(place, _)| place),
        Some(0),
        "the run the answer decoded is the one on the window"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// A GIF of `frames` four-by-four frames written by the `gif` crate's own encoder: a real file of real
/// frame records, which is what the loader is handed.
fn a_gif_of_places(path: &Path, frames: usize) {
    // Black, white, red and blue, as GIF colour indices 0 to 3.
    const PALETTE: [u8; 12] = [0, 0, 0, 255, 255, 255, 255, 0, 0, 0, 0, 255];
    let mut bytes = Vec::new();
    {
        let mut encoder = gif::Encoder::new(&mut bytes, 4, 4, &PALETTE).expect("a GIF encoder");
        for index in 0..frames {
            encoder
                .write_frame(&gif::Frame {
                    width: 4,
                    height: 4,
                    delay: 5,
                    buffer: std::borrow::Cow::Owned(vec![(index % 4) as u8; 16]),
                    ..gif::Frame::default()
                })
                .expect("a written frame");
        }
    }
    std::fs::write(path, bytes).expect("a written GIF");
}

/// **A shrink of an animated WebP's frame reads libwebp's own buffer** rather than a copy of it
/// swapped into RGBA and back: the four bytes of a pixel move together, so a target pixel is the
/// source pixel its centre lands in, taken straight out of the buffer (see
/// `decode_webp_animation_frame_to_image`).
#[test]
fn a_shrunken_webp_frame_is_the_nearest_pixels_of_the_frame_libwebp_filled() {
    let (orig_width, orig_height) = (4u32, 4u32);
    // Every source pixel says where it is in the frame: blue is its row, green its column, and red
    // the value that says the pixel was moved whole rather than through a channel swap.
    let mut bgra = Vec::new();
    for row in 0..orig_height {
        for column in 0..orig_width {
            bgra.extend_from_slice(&[200, column as u8, row as u8, 255]);
        }
    }

    let frame = decode_webp_animation_frame_to_image(&bgra, orig_width, orig_height, 2, 2, 40)
        .expect("a frame of the size the buffer holds");

    assert_eq!(
        (frame.width, frame.height),
        (2, 2),
        "the box the frame was asked for"
    );
    assert_eq!(frame.delay_ms, 40, "and the hold the file gives it");
    assert_eq!(
        frame.pixels,
        vec![200, 1, 1, 255, 200, 3, 1, 255, 200, 1, 3, 255, 200, 3, 3, 255],
        "the source pixels the target pixels' centres land in, in the frame's own order and \
         untouched: a frame read through an RGBA swap would be the same picture transposed"
    );
}

/// **An enlarged frame is bit for bit the frame the channel swaps made.** A `Triangle` filter weights
/// each of the four byte lanes on its own, so resizing the frame as four-byte pixels answers what the
/// swap to RGBA, the resize and the swap back answered — two full-frame loops and their buffers for
/// pixels that were already the ones the resize wanted (see
/// `decode_webp_animation_frame_to_image`).
#[test]
fn an_enlarged_webp_frame_is_bit_for_bit_the_frame_the_channel_swaps_made() {
    let (orig_width, orig_height) = (5u32, 3u32);
    let bgra: Vec<u8> = (0..orig_width * orig_height)
        .flat_map(|pixel| {
            let pixel = pixel as u8;
            [
                pixel.wrapping_mul(7),
                pixel.wrapping_mul(11),
                pixel.wrapping_mul(13),
                255 - pixel,
            ]
        })
        .collect();

    let frame = decode_webp_animation_frame_to_image(&bgra, orig_width, orig_height, 13, 9, 16)
        .expect("a frame of the size the buffer holds");

    // The road the frame took before its channels were left alone: swap to RGBA, resize, swap back.
    let mut rgba = Vec::with_capacity(bgra.len());
    for chunk in bgra.as_chunks::<4>().0 {
        rgba.extend_from_slice(&[chunk[2], chunk[1], chunk[0], chunk[3]]);
    }
    let resized = image::imageops::resize(
        &image::RgbaImage::from_raw(orig_width, orig_height, rgba).expect("the frame's own size"),
        13,
        9,
        image::imageops::FilterType::Triangle,
    );

    assert_eq!(
        (frame.width, frame.height),
        (13, 9),
        "the box the frame was asked for"
    );
    assert_eq!(
        frame.pixels,
        rgba_to_bgra(&resized.into_raw()),
        "the same pixels the two swaps and the resize left, in the same order"
    );
}

/// **A decode resumed at a place carries on from the frame its own startup answer stopped at.** The
/// file used to be opened a second time and every frame before the place decoded again before the
/// pass that answers the file's head could begin, so a take-up held the picture while a walk it had
/// already paid for was repeated (see `load_animated_gif`).
#[test]
fn a_resumed_decode_carries_on_from_the_frame_its_own_startup_answer_stopped_at() {
    let folder = std::env::temp_dir().join("pin-frames-play-handoff-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.gif");
    a_gif_of_places(&path, 8);

    let mut media = load_animated_gif(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        4,
    )
    .expect("a decode begun at the file's fifth place is a stream");
    assert_eq!(
        places_of_the_run(&media),
        vec![4, 5],
        "the startup answer is the frames the place begins with"
    );
    let shared = media.shared_frames.clone().expect("a stream");

    // The pass the startup answer handed over, and then the pass that answers the file's head.
    let delivered = the_places_the_stream_answers(&shared, 6);
    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.is_fully_loaded() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    media.cancel_background_work();

    assert_eq!(
        delivered,
        vec![6, 7, 0, 1, 2, 3],
        "the frames the startup answer stopped before, and then the file's head round to the place \
         the resumed decode began at"
    );
    assert!(
        media.is_fully_loaded(),
        "and the two passes together are the file in hand whole"
    );
    assert_eq!(
        shared
            .lock()
            .ok()
            .and_then(|streamed| streamed.total_frames),
        Some(8),
        "the length the pass that read the file to its end says"
    );

    let mut run = places_of_the_run(&media);
    run.extend(delivered);
    run.sort_unstable();
    assert_eq!(
        run,
        (0..8).collect::<Vec<_>>(),
        "every place of the file, each of them once"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **An APNG's resume carries on from the frame its startup answer stopped at too**: the frame
/// iterator the startup read stopped in is the one the pass that follows reads from, rather than the
/// file opened again and every frame before the place decoded again (see `load_animated_apng`).
#[test]
fn a_resumed_apng_carries_on_from_the_frame_its_own_startup_answer_stopped_at() {
    let folder = std::env::temp_dir().join("pin-frames-play-apng-handoff-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.png");
    an_apng_of_places(&path, 4);

    let mut media = load_animated_apng(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        1,
    )
    .expect("a decode begun at the file's second place is a stream");
    assert_eq!(
        places_of_the_run(&media),
        vec![1, 2],
        "the startup answer is the frames the place begins with"
    );
    let shared = media.shared_frames.clone().expect("a stream");

    let delivered = the_places_the_stream_answers(&shared, 2);
    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.is_fully_loaded() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    media.cancel_background_work();

    assert_eq!(
        delivered,
        vec![3, 0],
        "the frame after the startup answer, and then the file's head round to the place the \
         resumed decode began at"
    );
    assert!(
        media.is_fully_loaded(),
        "and the two passes together are the file in hand whole"
    );
    assert_eq!(
        shared
            .lock()
            .ok()
            .and_then(|streamed| streamed.total_frames),
        Some(4),
        "the length of the file the pass that reached its end read"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A WebP's startup answer and the pass that follows are one decode of the file.** libwebp's
/// decoder is made once for the startup read and carried into the pass that continues from it, so a
/// resumed decode answers the file's tail and then its head without the file being decoded twice (see
/// `load_animated_webp`).
#[test]
fn a_resumed_webp_carries_on_from_the_decoder_its_own_startup_answer_stopped_in() {
    let folder = std::env::temp_dir().join("pin-frames-play-webp-handoff-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.webp");
    a_webp_of_places(&path, 4);

    // The file's first frame: the startup answer is its head, and the stream says the rest.
    let mut media = load_animated_webp(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("a four-frame animation is a stream");
    assert_eq!(
        places_of_the_run(&media),
        vec![0, 1],
        "the startup answer is the file's first frames"
    );
    let shared = media.shared_frames.clone().expect("a stream");
    assert_eq!(
        the_places_the_stream_answers(&shared, 2),
        vec![2, 3],
        "and the pass that carries on from the decoder it stopped in says the frames after them"
    );
    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.is_fully_loaded() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    assert!(
        media.is_fully_loaded(),
        "a pass that read the file with nothing given back is the file in hand whole"
    );
    assert_eq!(
        shared
            .lock()
            .ok()
            .and_then(|streamed| streamed.total_frames),
        Some(4),
        "at the length the file has"
    );
    media.cancel_background_work();

    // And a decode begun at the file's last two frames: the startup answer is its tail, and the pass
    // that follows answers the head up to the place the decode began at.
    let mut media = load_animated_webp(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        2,
    )
    .expect("a decode begun at a place in a four-frame animation is a stream");
    assert_eq!(
        places_of_the_run(&media),
        vec![2, 3],
        "the startup answer is the frames the place begins with"
    );
    let shared = media.shared_frames.clone().expect("a stream");
    assert_eq!(
        the_places_the_stream_answers(&shared, 2),
        vec![0, 1],
        "and the pass that follows says the file's head, up to the place the resumed one began at"
    );
    let deadline = Instant::now() + Duration::from_secs(20);
    while !media.is_fully_loaded() && Instant::now() < deadline {
        std::thread::sleep(Duration::from_millis(1));
    }
    media.cancel_background_work();
    assert!(
        media.is_fully_loaded(),
        "the tail the decode began at and the head it answered are the whole of the file"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A WebP decode asked for a place the file does not reach is read from its first frame instead**,
/// and the answer is the same run a decode begun at the file would have given: nothing of the place
/// is left standing in the run (see `keep_animation_place` and `load_animated_webp`).
#[test]
fn a_webp_decode_begun_past_the_end_of_the_file_is_read_from_its_first_frame() {
    let folder = std::env::temp_dir().join("pin-frames-play-webp-place-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("a-place-past-the-end.webp");
    a_webp_of_places(&path, 4);

    // The file's last frame is the place the decode begins at, so the file ends within a frame of it:
    // a run of that frame alone is nothing to play.
    let mut media = load_animated_webp(
        &path,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        3,
    )
    .expect("a place the file ends within a frame of is read from the file's first frame");
    assert_eq!(
        places_of_the_run(&media),
        vec![0, 1],
        "the file read from its first frame rather than the tail of a place nothing follows"
    );
    let shared = media.shared_frames.clone().expect("a stream");
    assert_eq!(
        the_places_the_stream_answers(&shared, 2),
        vec![2, 3],
        "and the rest of the file after them"
    );
    media.cancel_background_work();

    let _ = std::fs::remove_dir_all(&folder);
}

/// **A decode whose cancel was raised before it began answers nothing at all**, whether the caller or
/// the startup fill's own thread reads it: the answer comes back over a channel either way, so a file
/// nobody is waiting for a picture of is never a look that never returns (see `load_animated_webp`).
#[test]
fn a_webp_decode_cancelled_before_it_begins_answers_nothing() {
    let folder = std::env::temp_dir().join("pin-frames-play-webp-cancel-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("cancelled.webp");
    a_webp_of_places(&path, 4);

    assert!(
        load_animated_webp(
            &path,
            64,
            64,
            PreviewScale::Percent(100),
            Arc::new(AtomicBool::new(true)),
            0,
        )
        .is_none(),
        "a decode nobody is waiting for any more is no answer at all"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// The places the stream answers, taken as they arrive, until it has answered `count` of them or the
/// wait runs out — what the player's own tick draws out of the queue.
fn the_places_the_stream_answers(shared: &Arc<Mutex<StreamedFrames>>, count: usize) -> Vec<usize> {
    let mut answered = Vec::new();
    let deadline = Instant::now() + Duration::from_secs(20);
    while answered.len() < count && Instant::now() < deadline {
        if let Ok(mut streamed) = shared.lock() {
            answered.extend(streamed.queue.drain(..).map(|frame| frame.file_index));
        }
        std::thread::sleep(Duration::from_millis(1));
    }

    answered
}

/// A four-by-four-eight WebP animation of `frames` frames, each frame flat at a shade of its own place
/// in the run, written by the same libwebp that reads it back.
fn a_webp_of_places(path: &Path, frames: usize) {
    let dimensions = (8u32, 8u32);
    let mut encoder = webp_animation::Encoder::new(dimensions).expect("a WebP encoder");
    for index in 0..frames {
        let shade = (index * 40) as u8;
        let pixels: Vec<u8> = [shade, shade, shade, 255]
            .into_iter()
            .cycle()
            .take((dimensions.0 * dimensions.1 * 4) as usize)
            .collect();
        encoder
            .add_frame(&pixels, index as i32 * 100)
            .expect("a written frame");
    }
    let bytes = encoder
        .finalize(frames as i32 * 100)
        .expect("a written animation");
    std::fs::write(path, bytes.as_ref()).expect("a written WebP");
}

/// An animated PNG of `frames` two-by-two frames, written by hand: the `image` crate reads an APNG but
/// writes only a still one, and a fixture that is not a real APNG would prove nothing about the
/// decoder's own frame walk. Every frame's fallback colour is its place in the run.
fn an_apng_of_places(path: &Path, frames: usize) {
    /// The CRC-32 every PNG chunk is sealed with.
    fn crc32(bytes: &[u8]) -> u32 {
        let mut crc = 0xFFFF_FFFFu32;
        for byte in bytes {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                let mask = (crc & 1).wrapping_neg();
                crc = (crc >> 1) ^ (0xEDB8_8320 & mask);
            }
        }
        !crc
    }

    /// One chunk: its length, its kind and body, and the CRC over both.
    fn chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
        let mut sealed = kind.to_vec();
        sealed.extend_from_slice(body);

        let mut chunk = (body.len() as u32).to_be_bytes().to_vec();
        chunk.extend_from_slice(&sealed);
        chunk.extend_from_slice(&crc32(&sealed).to_be_bytes());
        chunk
    }

    /// A frame's two rows as the zlib stream an image chunk carries: a stored deflate block, which is
    /// the bytes themselves with a length in front of them.
    fn a_frame_of_place(place: u8) -> Vec<u8> {
        let mut rows = Vec::new();
        for _ in 0..2 {
            rows.push(0); // the row's filter: none
            rows.extend((0..2u8).flat_map(|column| [place, column, 0, 255]));
        }

        let mut stream = vec![0x78, 0x01, 0x01];
        stream.extend_from_slice(&(rows.len() as u16).to_le_bytes());
        stream.extend_from_slice(&(!(rows.len() as u16)).to_le_bytes());
        stream.extend_from_slice(&rows);
        let (mut low, mut high) = (1u32, 0u32);
        for byte in &rows {
            low = (low + u32::from(*byte)) % 65_521;
            high = (high + low) % 65_521;
        }
        stream.extend_from_slice(&((high << 16) | low).to_be_bytes());

        stream
    }

    let mut bytes = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    let mut image = 2u32.to_be_bytes().to_vec();
    image.extend_from_slice(&2u32.to_be_bytes());
    // Eight bits a channel, RGBA, and the three methods a PNG has only one of.
    image.extend_from_slice(&[8, 6, 0, 0, 0]);
    bytes.extend(chunk(b"IHDR", &image));

    let mut control = (frames as u32).to_be_bytes().to_vec();
    control.extend_from_slice(&0u32.to_be_bytes()); // looping for ever
    bytes.extend(chunk(b"acTL", &control));

    // Every frame's control and image chunks share one running sequence number.
    let mut sequence = 0u32;
    for place in 0..frames {
        // A two-by-two frame at the canvas's own origin, a tenth of a second long, disposed of by
        // leaving it and blended by covering what is under it.
        let mut frame_control = sequence.to_be_bytes().to_vec();
        sequence += 1;
        frame_control.extend_from_slice(&2u32.to_be_bytes());
        frame_control.extend_from_slice(&2u32.to_be_bytes());
        frame_control.extend_from_slice(&0u32.to_be_bytes());
        frame_control.extend_from_slice(&0u32.to_be_bytes());
        frame_control.extend_from_slice(&1u16.to_be_bytes());
        frame_control.extend_from_slice(&10u16.to_be_bytes());
        frame_control.extend_from_slice(&[0, 0]);
        bytes.extend(chunk(b"fcTL", &frame_control));

        if place == 0 {
            // The first frame is the file's own image, so the animation begins at the file's head
            // rather than at a thumbnail the decoder would have to step over.
            bytes.extend(chunk(b"IDAT", &a_frame_of_place(place as u8)));
        } else {
            let mut data = sequence.to_be_bytes().to_vec();
            sequence += 1;
            data.extend_from_slice(&a_frame_of_place(place as u8));
            bytes.extend(chunk(b"fdAT", &data));
        }
    }
    bytes.extend(chunk(b"IEND", &[]));

    std::fs::write(path, bytes).expect("a written APNG");
}
