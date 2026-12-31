//! Pinned played-picture (GIF/APNG/WebP) tests: transport-bar gating, track-share frame mapping,
//! playback pace, streaming windows, and take-up/relayout/capture-loss state handoffs.

use super::*;

/// Played-picture gate: only app-decoded frame streams (GIF/APNG/WebP) get a transport bar with a
/// frame track and no player-backed controls (`pin_transport_kind`, `is_played_picture`,
/// `pin_transport_live`). Whole-file/engine sequences (HEIF/AVIF via `load_animated_heif`, JXL via
/// `load_animated_jxl`) are not played pictures.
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

    // Films (`Video`, `NativeVideo`) are live (player-backed controls); `Audio`, `StaticImage` and
    // `None` have no transport kind.
    assert!(pin_transport_live(Some(MediaType::Video)));
    assert!(pin_transport_live(Some(MediaType::NativeVideo)));
    assert!(!pin_transport_kind(Some(MediaType::Audio)));
    assert!(!pin_transport_kind(Some(MediaType::StaticImage)));
    assert!(!pin_transport_kind(None));
}

/// Bar values for a pinned played picture: `PinFps::pace()` opens at `detected` rounded to nearest
/// whole frames/s (`12.5 -> 13`), and `pin_duration` reads the run length from
/// `transport.duration` (UNIT: seconds).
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

    // WHY: `wanted` overrides `detected` in `PinFps::pace`; `keep_animation_place` carries
    // `AnimationPlayback::wanted` across relayouts so a scrub does not snap the slider back to the
    // file's own pace.
    pin.fps.wanted = Some(30);
    assert_eq!(pin.fps.pace(), 30);
}

/// Requested pace scales each frame's delay rather than replacing it: `delay_scale()` is
/// `detected / wanted` (twice the file's rate -> 0.5x every delay, half -> 2x), preserving
/// per-frame ratios. CONTRACT: scaled delay is floored at
/// `min(1000 / wanted, source_delay_ms)`; GIF/APNG have no WebP config floor
/// (`src/ui/preview_window/media_types.rs::effective_frame_delay_ms`).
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

    // `detected == 0.0` when `crate::formats::animation_frames::timeline` could not walk the file:
    // `delay_scale()` stays 1.0 whatever `wanted` asks (no base to scale against), so authored
    // delays are kept.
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

/// Track share maps to a file frame index, not a player second: `FrameTimeline::index_at_share` is
/// time-based over `starts_ms` (clamped `0.0..=1.0`; 0.0 -> frame 0, 1.0 -> last frame).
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

    // Single-frame run: `pin_frame_share` requires `frames() > 1` and returns `None` otherwise, so
    // `pinned_transport_press` declines the press (no track to drag).
    let one_frame = crate::formats::animation_frames::FrameTimeline::of_delays(&[100]);
    assert_eq!(one_frame.frames(), 1);
    assert_eq!(one_frame.index_at_share(1.0), 0);
}

/// Track scrub never replaces `CURRENT_MEDIA`: an exact in-run frame moves the playhead
/// (`MediaData::show_the_frame`); a frame held by `pin_scrub`/`pin_index` is painted beside the
/// run via `shown_for_the_hand` (playhead untouched). `settle_the_picture_on` drops
/// `shown_for_the_hand` and lands the playhead on the nearest frame of the media's own run.
#[test]
fn a_hand_on_the_track_paints_the_frame_it_named_without_replacing_the_media() {
    // GOTCHA: `CURRENT_MEDIA` and `pin_scrub` are process-global; tests that swap them serialize
    // via `src/ui/preview_window/tests.rs::the_room_to_itself`.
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

    // Step 1 of `show_the_frame_of`: the frame is in the media's own run -> `show_the_frame` moves
    // the playhead (cheapest answer, clears `shown_for_the_hand`) and returns true.
    stand(a_run(&[40, 41, 42]));
    assert!(show_the_frame_of(&path, 41), "a frame of the run in hand");
    assert_eq!(playhead(), Some(41), "and the playhead is on it");
    assert_eq!(shown(), None, "with no frame painted beside the run");

    // Step 2: `pin_scrub` (or `pin_index`) holds the exact frame -> `shown_for_the_hand = Some(..)`,
    // media run and playhead untouched, no file re-walk.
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

    // Step 3: nothing holds the exact place -> `nearest_frame_to` of the media run (300 -> 42,
    // 5 -> 40); own-run nearest moves the playhead and returns false (not the exact frame).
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

    // `settle_the_picture_on`: `shown_for_the_hand = None`; playhead moves to
    // `nearest_frame_to(5)` = 40. No decode, no media replacement.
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

/// `MediaData::paused` holds the playhead (`advance_frame` returns false without moving
/// `current_frame` however late `last_frame_time` is); releasing rebases `last_frame_time` via
/// `hold_the_picture_itself(false)` so the hold stretch is not caught up as a burst of frames.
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

    // Paused: `advance_frame` leaves `current_frame` at 0 despite a 5 s late clock.
    media.paused = true;
    media.last_frame_time = Instant::now() - Duration::from_secs(5);
    assert!(
        !media.advance_frame(),
        "a picture a hand paused does not move"
    );
    assert_eq!(media.current_frame, 0, "and stands where it was held");

    // Released with a rebased clock (20 ms ago): advances one 16 ms frame, not the held stretch.
    media.paused = false;
    media.last_frame_time = Instant::now() - Duration::from_millis(20);
    assert!(media.advance_frame(), "and one nobody holds plays on");
    assert_eq!(
        media.current_frame, 1,
        "one frame past the one it was held on rather than the whole run"
    );
}

/// End-of-run wrap (`MediaData::advance_frame`): `current_frame = 0` when `is_fully_loaded` or
/// `has_all_file_frames`, `!frames_were_released()`, and `frame_of_file_start()` finds a
/// `file_index == 0` frame. An unreleased run is kept sorted by `file_index`, so index 0 is its
/// first place: the file's head when contiguous from 0, its own first place for a part-way run.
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
    // Sets a 100 ms frame late for 100 ms delays: one frame is due per call (`last_frame_time +=
    // delay` in `advance_frame`; a larger debt skips several frames in one call).
    let a_frame_later = |media: &mut MediaData| {
        media.last_frame_time = Instant::now() - Duration::from_millis(100);
        assert!(media.advance_frame(), "a run at its end plays on");
    };

    // Run [0,1,2,3] from its last index: wraps to index 0 = file frame 0.
    let mut media = a_run(&[0, 1, 2, 3]);
    media.current_frame = 3;
    a_frame_later(&mut media);
    assert_eq!(
        media.current_frame_of_file(),
        Some(0),
        "the picture starts again at the frame the file begins with"
    );

    // Part-way run [180,181,0,1] from its last index: wraps to its own index 0 (180), so the whole
    // run cycles in order. Wrapping to the `file_index == 0` frame instead would replay only the
    // head (0,1,0,1,...).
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

/// Tail-only run (`frame_of_file_start()` is `None`: head never delivered, e.g. a cancelled head
/// pass) holds its last frame: `advance_frame` refuses the wrap arm rather than replaying the tail
/// from its own index 0.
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

    // Repeated calls stay put: nothing wraps a tail-only run.
    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(!media.advance_frame());
    assert_eq!(media.current_frame_of_file(), Some(199));
}

/// Cancelled stream (`stream_cancel` set, thread `finished`, `all_frames_loaded` false): neither
/// `is_fully_loaded` nor `has_all_file_frames` holds, so `advance_frame` takes the hold arm and
/// stays on the tail's last frame — never wrapping to the run's own first frame (old bug: reading
/// thread exit as "all frames loaded"; see `cancel_background_work`, `frame_of_file_start`).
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
        // Thread left without `all_frames_loaded` ever being set (`finished` is written by the
        // `FrameStreamFinished` drop guard, `load_animated_gif`).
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

/// `MediaData::retained_room`: a pinned animation gets the tray's
/// `Performance → Memory → Animated Image` budget
/// (`crate::config::config::animated_webp_budget_bytes` minus `pin_index::held_bytes`) so a
/// fitting run is held whole for track drags; hover and non-animation media get
/// `ANIMATION_RETAINED_BYTES` (128 MiB).
#[test]
fn a_pinned_pictures_retained_room_is_its_own_budget_and_a_hover_keeps_the_constant() {
    // GOTCHA: `PIN_STATE` and `CURRENT_MEDIA` are process-global; `the_room_to_itself` serializes
    // tests that stand a pin or replace the media.
    let _room = the_room_to_itself();
    let a_picture = |kind: MediaType| {
        static_image_media(Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)), kind)
    };
    let budget = crate::config::config::animated_webp_budget_bytes();
    let previous_pin = take_pin_for_a_test();

    // Hover (no pin): room is the fixed `ANIMATION_RETAINED_BYTES`.
    assert_eq!(
        a_picture(MediaType::AnimatedGif).retained_room(),
        ANIMATION_RETAINED_BYTES,
        "a hover's run keeps the constant it always had"
    );

    // Pinned (`stand_pin`): room is `animated_webp_budget_bytes()` (tray row `Animated Image`).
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

    // Still (`StaticImage`): not an animation, so room stays `ANIMATION_RETAINED_BYTES`.
    assert_eq!(
        a_picture(MediaType::StaticImage).retained_room(),
        ANIMATION_RETAINED_BYTES
    );

    stand_pin(previous_pin);
}

/// `settle_the_picture_on` after a resize: `keep_animation_place` merges the old run with the new
/// box's decode by `file_index` (`merge_the_run`), so the run holds every place the hand can name
/// even while `all_frames_loaded` is false; the release lands the playhead exactly on the named
/// place (299). Leaving the playhead untouched on a filling run sought nowhere.
#[test]
fn a_release_after_a_resize_seeks_to_the_frame_the_hand_left() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
    let _room = the_room_to_itself();
    let frame = |file_index: usize, side: u32| {
        let mut frame = ImageFrame::new(vec![0u8; 4], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Run a box-change merge leaves: places 0..300, frame 140 at the new 8x8 box (others 4x4),
    // stream still filling (`all_frames_loaded` false).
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

/// Track scrub while the stream still fills: `show_the_frame_of` step 1 answers from the media run
/// (`MediaData::show_the_frame`) before waiting for `all_frames_loaded`, because
/// `keep_animation_place` merged the old run's places into the new media. Both 10 and 200 are in
/// the run -> exact answers, playhead moved, `shown_for_the_hand` stays `None`.
#[test]
fn a_hand_on_the_track_is_shown_the_place_it_names_while_the_stream_is_still_filling() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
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

/// Short decode answers three distinct facts: `stream_has_finished` true (thread gone -> not
/// `is_streaming`, no spinner), `is_fully_loaded` false (run cannot wrap) and `run_stopped_short`
/// true (pin take-up forces its own run; see `MediaData::stream_has_finished`, `is_fully_loaded`,
/// `run_stopped_short`).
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
    // Stream still running (`finished` false): `is_streaming` true, `run_stopped_short` false.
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

    // Thread leaves without setting `all_frames_loaded` (finished = true, flag stays false);
    // `cancel_background_work` only sets the stop flag. Reading thread exit as "all frames loaded"
    // is what let a tail-only run wrap to its own first frame.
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

/// `a_pinned_picture_needs_its_own_run` = `stopped_short || released || held < content` on either
/// axis (held/content in pixels): a pin decodes its own run only when the hover media stopped
/// short, released frames, or is smaller than the content band. Otherwise the hover run is already
/// the run the pin would decode.
#[test]
fn a_pinned_picture_asks_for_its_own_run_only_where_the_hover_left_it_short() {
    // stopped_short = true: decode ended before the whole file, any frame size.
    assert!(
        a_pinned_picture_needs_its_own_run((400, 300), (400, 300), true, false),
        "a decode that ended without the file is a run the pin cannot play"
    );
    // released = true: frames were given back under the hover room (`frames_were_released`);
    // they cannot be recovered.
    assert!(
        a_pinned_picture_needs_its_own_run((400, 300), (400, 300), false, true),
        "a released run is short of the frames the pin's own room would have held"
    );
    // held 200x150 < content 400x300 on both axes -> own decode for the band's pixels.
    assert!(
        a_pinned_picture_needs_its_own_run((200, 150), (400, 300), false, false),
        "a frame smaller than the band is a picture drawn soft where the file has the pixels"
    );
    // Healthy 800x600 run >= 400x300 content -> false (nothing owed).
    assert!(
        !a_pinned_picture_needs_its_own_run((800, 600), (400, 300), false, false),
        "a run the hover finished at a size that covers the band is the run the pin would decode"
    );
}

/// `take_pin_relayout`'s `adds_nothing` gate (skip an animation answer no bigger than the held
/// frame on both axes) is bypassed when `held_is_short` (`run_stopped_short()` or
/// `frames_were_released()`) holds: an equal-size answer still installs, since dropping it would
/// leave the stopped-short run frozen (it cannot advance without a whole decode).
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

    // Held run left by the hover: tail 180..199, stream finished without `all_frames_loaded`,
    // 400x400 frames (>= the 400x300 band).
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

    // Answer frames are 400x400 (same as held): `adds_nothing` would drop this for a healthy run.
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

/// Starved-playhead release: two frames each just over half of `ANIMATION_RETAINED_BYTES` are
/// together over the room, and the playhead sits on the last frame held. `sync_shared_frames` sees
/// `frames.len() <= current_frame + 1` (`starved`), calls `release_played_frames(true)` (skips the
/// `ANIMATION_RELEASE_BYTES` threshold, keeps only the playhead frame) and drains queued frames —
/// without this the decoder parked in `await_frame_queue_room` (frozen picture).
#[test]
fn two_frames_as_large_as_the_whole_room_still_advance_one_frame_at_a_time() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Not pinned: `retained_room()` = `ANIMATION_RETAINED_BYTES` (128 MiB); each large frame is
    // 64 MiB + 1 byte, so two exceed it.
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
    // Playhead on the last held frame (index 1 -> file place 1): the starved case.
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

    // Next tick: queued frames already drained; advances to file place 3, keeping the release.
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

/// `Drop for MediaData` calls `cancel_background_work`, setting the held `stream_cancel` flag
/// (Release) whichever road dropped the media (hover replaced, pin taken down, load for a gone
/// window) — an uncancelled decoder would stay parked in
/// `src/ui/preview_window/animated.rs::await_frame_queue_room`.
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

/// `PinnedTakeUp` (RAII guard on `pin_take_up_in_flight`) makes
/// `src/ui/preview_window/requests.rs::hide_preview` early-return
/// for the in-flight take-up: the pinning middle-click raises the listing and moves focus, and the
/// Explorer hook's hides behind it would otherwise cancel the inherited animation and freeze it on
/// the press frame. The guard clears the flag on drop however the take-up ends.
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

/// `src/ui/preview_window/pin_drag.rs::pin_capture_lost` mid-scrub: a lost capture never reaches
/// `pinned_transport_release`,
/// so the captured `fps.seeking_frame` is read before state clears, `settle_the_picture_on(frame)`
/// drops `shown_for_the_hand` and lands the playhead on the nearest run frame, and
/// `hold_the_picture_on_its_frame(false)` releases the picture hold.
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
    // Frame painted beside the run (not in it): `shown_for_the_hand`.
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

/// `reconcile_swap_take_up` clears outgoing-file drag state (`PinFps::seeking`, `seeking_frame`,
/// `dragging`, `held`; `PinTransport::seeking`, `pressed`) before the take-up replaces the pin:
/// left standing, the incoming file's bar would paint/seek at the outgoing file's frame/second.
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

/// `file_index` of each frame in `media.frames`, in run order.
fn places_of_the_run(media: &MediaData) -> Vec<usize> {
    media.frames.iter().map(|frame| frame.file_index).collect()
}

/// Push one 1x1 frame per `place` (as `file_index`) onto `media.shared_frames` queue like a fresh
/// decoder answer, then drain it into the run via `MediaData::sync_shared_frames`.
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

/// Take-up merge (`keep_animation_place` -> `merge_the_run`): hover run 14..=25 (released; head
/// 0..=13 given back under the hover room) merged with resumed answer places 15,16 stays 14..=25 in
/// file order. The stream then answers 26..=59 and the head 0..=13: unreleased `sync_shared_frames`
/// inserts each absent place at its sorted `file_index`, so the run becomes 0..=59 with the
/// playhead still on place 15 and `advance_frame` cycles the whole file.
#[test]
fn a_released_hover_taken_up_into_a_pin_plays_the_whole_of_its_file_and_never_loops_its_head() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // Hover: frames 14..=25, `released: true` (head 0..=13 given back), playhead index 1 = file
    // place 15.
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

    // Pin's resumed decode: startup answer places 15,16 (`ANIMATION_STARTUP_FRAMES` = 2), merged into
    // the hover run by `keep_animation_place`.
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

    // Tail after the resume place: stream answers 26..=59; playhead stays on place 15.
    the_stream_answers(&mut media, 26..=59);
    assert_eq!(
        media.current_frame_of_file(),
        Some(15),
        "frames arriving after the playhead do not move it"
    );

    // Head the hover gave back: stream answers 0..=13; sorted insert shifts the playhead index to
    // keep place 15.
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

    // `all_frames_loaded = true`: 120 calls at 150 ms against 100 ms delays advance one frame each
    // (`last_frame_time += 100` leaves 50 ms), from place 15 -> 16..=59, 0..=59, 0..=15.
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

/// Released resumed decode pass rule (`load_animated_gif`): once `released` is set the head pass
/// must NOT stop at `resume_at` (`stop_at = None`); the replay pass runs from frame 0 through the
/// whole file, delivering 6..=19 then 0..=19 cycled — not stopping the head at `resume_at` and
/// re-delivering `0..resume_at` before the full replay from 0.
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

    // Decoder parks once its queue reaches `ANIMATION_QUEUE_FRAMES` (6): the tail pass has filled
    // the queue with 6..11 and blocks in `await_frame_queue_room`, so setting `released` here is
    // seen before its pass ends.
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

    // After startup answer 4,5 the stream owes 6..=19, then 0..=19 cycled twice (40 frames): the
    // released pass replays from frame 0.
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
    // Released run replays indefinitely; cancel the decoder instead of waiting for it to stop.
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

/// Truncated-file pass: the decoder fails mid-file (`failed` -> no replay, `decoded_whole` false),
/// so `stream_has_finished` is true, `is_fully_loaded` false and `run_stopped_short` true (see
/// `MediaData::stream_has_finished`, `is_fully_loaded`, `run_stopped_short`).
#[test]
fn a_pass_that_fails_part_way_through_a_file_never_marks_the_file_whole() {
    let folder = std::env::temp_dir().join("pin-frames-play-broken-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("broken.gif");
    a_gif_of_places(&path, 8);

    // Truncate 6 bytes off the GIF end: inside the last frame's image data, so the decoder yields
    // the earlier frames then hits a read error (`failed`) instead of a clean EOF.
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

/// `has_all_file_frames` lets a run wrap before `all_frames_loaded`: with
/// `streamed.total_frames = Some(12)` from the pass that reached EOF and `frames` the contiguous
/// file 0..12 with no release, `advance_frame` wraps to frame 0 while the head pass still runs.
/// Waiting for `all_frames_loaded` froze the last frame.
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
    // Resume read to EOF (`total_frames = Some(12)`) while `finished`/`decoded` stay false: head pass
    // still running.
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

/// `keep_animation_place` carries `known_frame_count()` across a take-up: a fully loaded hover run
/// 0..12 yields `known_total = Some(12)`; the resumed answer (places 3,4; not read to EOF) inherits
/// it in `known_total_frames`. Without it the merged 0..12 run reads as short
/// (`known_frame_count` None) and `advance_frame` holds its last frame instead of wrapping.
#[test]
fn a_warm_hover_taken_up_into_a_pin_carries_the_length_of_its_file() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // Hover: whole file 0..12 already decoded (`all_frames_loaded = true`), playhead on place 3.
    let mut hover = static_image_media(frame(0), MediaType::AnimatedGif);
    hover.frames = (0..12).map(frame).collect();
    hover.current_frame = 3;
    hover.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(hover);
    }

    // Take-up answer: resumed at place 3 (startup frames 3,4), `all_frames_loaded = false`, no total
    // yet.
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

/// Incomplete stream (`all_frames_loaded` false, `total_frames` None): `known_frame_count()` None
/// and `has_all_file_frames()` false, so `advance_frame` holds the last frame (place 5) rather
/// than wrapping the prefix while the rest arrives.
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

    // Fresh 500 ms debt: still holds place 5.
    media.last_frame_time = Instant::now() - Duration::from_millis(500);
    assert!(!media.advance_frame());
    assert_eq!(media.current_frame_of_file(), Some(5));
}

/// Taken-up tail run and late head (`keep_animation_place`): hover run 10..20 merged with resumed
/// answer places 12,13; `streamed.total_frames = Some(20)` is copied by `sync_shared_frames` into
/// `known_total_frames` (queue empty) while head places 0..=9 are missing, so `has_all_file_frames()`
/// is false and `advance_frame` holds place 19. Once 0..=9 arrive (sorted insert) the run is 0..20
/// and wraps to 0, though `all_frames_loaded` is still false.
#[test]
fn a_taken_up_run_missing_its_head_holds_and_then_plays_the_whole_file_round() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    // Hover: frames 10..19, `released: true` (head 0..9 given back), playhead index 2 = file place
    // 12.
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

    // Take-up answer: resumed decode at place 12 (startup frames 12,13).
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

    // Resume reached EOF: `streamed.total_frames = Some(20)`; head 0..9 not decoded yet, so the run
    // holds only 10..19.
    let shared = media.shared_frames.clone().expect("a stream");
    if let Ok(mut streamed) = shared.lock() {
        streamed.total_frames = Some(20);
    }
    // Queue empty: `sync_shared_frames` still copies `streamed.total_frames` into
    // `known_total_frames` under the shared lock.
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

    // Stream answers head 0..=9: sorted insert puts 0..9 before the tail; playhead index shifts +10
    // to keep place 19.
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

    // Fresh 150 ms debt for 100 ms delays: one frame due -> wrap to frame 0.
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

/// `StreamedFrames::total_frames` is written only by a non-cancelled, non-failed pass that ran to
/// EOF with `stop_at = None` (not a head pass stopped at `resume_at`); a fragment's end never records
/// a length.
#[test]
fn a_pass_that_reads_a_file_to_its_end_says_how_long_the_file_is() {
    let folder = std::env::temp_dir().join("pin-frames-play-total-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.gif");
    a_gif_of_places(&path, 8);

    // Resume at place 4: startup answer 4,5; pass 1 continues at 6, decodes 6,7 to EOF and records
    // total 8.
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

    // Pass cancelled before EOF records no total: only an uncancelled EOF pass sets `total_frames`
    // (pass rule in `src/ui/preview_window/animated.rs`), so this 20-frame file stays unknown when
    // stopped short.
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

/// `take_pin_relayout` drops a pending answer whose stream finished without `is_fully_loaded`
/// (`stream_has_finished && !is_fully_loaded` = `run_stopped_short`) while lacking a frame at or past
/// the pin's file place (wanted 34; answer holds 30..32): `relayout.take()` runs `Drop` (sets
/// `cancel`, cancels the decoded media) instead of holding the relayout forever.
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

    // Pin media: frames 30..59, playhead index 4 = file place 34, stream unfinished.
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

    // Answer: resumed at 30, frames 30..32 only, stream finished without `all_frames_loaded` -> never
    // holds 34.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(30), MediaType::AnimatedGif);
    decoded.frames = (30..33).map(frame).collect();
    decoded.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    decoded.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        // `finished = true` from the `FrameStreamFinished` drop guard; no more frames will arrive.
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

/// `take_pin_relayout` installs a decode that finished the whole file (`is_fully_loaded`; fixture
/// `all_frames_loaded: None`) even when the pin's place (40) is past every frame of a shorter
/// replacement file (0..7): the `caught_up` gate passes on `is_fully_loaded`, so the answer installs
/// instead of waiting for a place that never comes.
#[test]
fn a_whole_file_decode_is_installed_even_where_the_pin_played_past_the_end_of_the_file() {
    // GOTCHA: `CURRENT_MEDIA` is process-global; serialize via `the_room_to_itself`.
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

    // Held media: prior file frames 40..47, playhead index 0 = place 40, past the replacement file's
    // last place 7.
    let mut held = static_image_media(frame(4, 40), MediaType::AnimatedGif);
    held.frames = (40..48).map(|index| frame(4, index)).collect();
    held.current_frame = 0;
    held.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(held);
    }

    // Answer: whole shorter file 0..8 at 8x8 (`all_frames_loaded: None` -> `is_fully_loaded()` true),
    // larger than the held 4x4 so `adds_nothing` is false too.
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

/// Writes a GIF of `frames` 4x4 frames at `path` via the `gif` crate's encoder (delay 5 cs = 50 ms;
/// pixel index `place % 4`) — real GIF frame records, what `load_animated_gif` reads.
fn a_gif_of_places(path: &Path, frames: usize) {
    // GIF palette indices 0..=3: black, white, red, blue (RGB triples).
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

/// Shrink path of `decode_webp_animation_frame_to_image`: when `frame_resize_filter` picks Nearest
/// (neither target axis exceeds source), `nearest_shrink` copies whole 4-byte BGRA pixels straight
/// from libwebp's buffer (no RGBA swap): each target pixel takes the source pixel its centre lands
/// in.
#[test]
fn a_shrunken_webp_frame_is_the_nearest_pixels_of_the_frame_libwebp_filled() {
    let (orig_width, orig_height) = (4u32, 4u32);
    // BGRA bytes `[200, column, row, 255]`: G is the column, R the row, B is constant 200 so a
    // channel swap or byte reorder is detectable.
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

/// Enlarged WebP frame (`Triangle` filter): `image::imageops::resize` filters each byte lane
/// independently and alpha sits at byte 3 in both BGRA and RGBA, so resizing libwebp's BGRA bytes
/// as `RgbaImage` (no swaps) is bit-for-bit the old swap-to-RGBA -> resize -> swap-back path
/// (`decode_webp_animation_frame_to_image`).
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

    // Reference path: BGRA -> RGBA -> Triangle resize -> BGRA.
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

/// Resumed GIF decode continues the startup decoder: pass 1 starts at
/// `skip_frames = resume_at + ANIMATION_STARTUP_FRAMES` (6) and answers 6,7, then the head pass
/// answers 0..3 up to `resume_at` — all 8 places once over two passes instead of reopening the file
/// and re-decoding frames 0..5 to reach the resume place (`load_animated_gif`).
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

    // Stream answers 6,7 (pass 1 continuing the startup decoder), then head 0..3 (pass 2); 6 frames
    // drained.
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

/// Resumed APNG decode likewise continues the startup `ThreadFrames` iterator (`load_animated_apng`):
/// resume at 1 -> startup answer 1,2; pass 1 continues at 3 (answers 3), head pass answers 0 up to
/// `resume_at` 1 -> delivered [3, 0]; both passes together cover 0..4.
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

/// Resumed WebP decode shares one libwebp `webp_animation::Decoder` iterator from startup fill into
/// pass 1 (`load_animated_webp`, local `startup_iterator`): resume 0 answers startup 0,1 then pass 1
/// 2,3; resume 2 answers startup 2,3 then pass 1 (at EOF) and replay head pass 0,1 — one decode per
/// pass, never re-decoding the startup frames.
#[test]
fn a_resumed_webp_carries_on_from_the_decoder_its_own_startup_answer_stopped_in() {
    let folder = std::env::temp_dir().join("pin-frames-play-webp-handoff-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("resumed.webp");
    a_webp_of_places(&path, 4);

    // Resume 0: startup answer 0,1; pass 1 continues the same iterator at 2.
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

    // Resume 2: startup answer 2,3; pass 1 starts at 4 (EOF, records total 4), replay head pass
    // delivers 0,1 (stops at resume_at).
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

/// `load_animated_webp` retries from frame 0 when the resume place yields nothing playable
/// (`nothing_to_play`: no startup frames, or EOF within one frame of the place) and `resume_at > 0`;
/// resume 3 on a 4-frame file is the latter, so the answer is the whole-file startup run 0,1.
#[test]
fn a_webp_decode_begun_past_the_end_of_the_file_is_read_from_its_first_frame() {
    let folder = std::env::temp_dir().join("pin-frames-play-webp-place-tests");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let path = folder.join("a-place-past-the-end.webp");
    a_webp_of_places(&path, 4);

    // Resume 3 on a 4-frame file: startup fills [3] then hits EOF (len <= 1) -> nothing_to_play ->
    // retry at frame 0.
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

/// `load_animated_webp` with `cancel` already set returns `None`: the caller-side check returns
/// before the buffer is read or the thread spawned, and the thread's own cancel checks return early
/// (dropping `startup_tx`), so `startup_rx.recv()` yields `None` — no blocking look.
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

/// Drain `shared.queue` (`file_index` places) once per lock until `count` answered or the 20 s
/// deadline (can overshoot `count` by one drain); mimics the loop tick's `sync_shared_frames` drain.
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

/// Writes an 8x8 animated WebP of `frames` frames at `path` via libwebp: frame `i` flat RGBA grey
/// `i * 40`, timestamp `i * 100` ms (final timestamp `frames * 100`).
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

/// Writes a hand-built APNG of `frames` 2x2 frames at `path` (`image` reads APNG but cannot write
/// one): each frame's red channel is its place, green its column. Real `acTL`/`fcTL`/`fdAT` chunks
/// so the `image` APNG frame walk is exercised.
fn an_apng_of_places(path: &Path, frames: usize) {
    /// PNG chunk CRC-32 (reflected polynomial `0xEDB8_8320`, init/final `0xFFFF_FFFF`).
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

    /// One PNG chunk: `body.len()` big-endian u32, 4-byte kind + body, CRC-32 over kind+body
    /// (big-endian).
    fn chunk(kind: &[u8; 4], body: &[u8]) -> Vec<u8> {
        let mut sealed = kind.to_vec();
        sealed.extend_from_slice(body);

        let mut chunk = (body.len() as u32).to_be_bytes().to_vec();
        chunk.extend_from_slice(&sealed);
        chunk.extend_from_slice(&crc32(&sealed).to_be_bytes());
        chunk
    }

    /// Two 2-pixel rows as a zlib stream for an image chunk: `0x78 0x01` header, 0x01 (BFINAL=1,
    /// BTYPE=00 stored) block, LEN/NLEN little-endian u16, raw rows, Adler-32 big-endian.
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
    // IHDR tail: bit depth 8, colour type 6 (RGBA), compression 0, filter 0, interlace 0.
    image.extend_from_slice(&[8, 6, 0, 0, 0]);
    bytes.extend(chunk(b"IHDR", &image));

    let mut control = (frames as u32).to_be_bytes().to_vec();
    control.extend_from_slice(&0u32.to_be_bytes()); // looping for ever
    bytes.extend(chunk(b"acTL", &control));

    // fcTL and fdAT share one running sequence number (IDAT carries none).
    let mut sequence = 0u32;
    for place in 0..frames {
        // Frame at (0,0), 2x2, delay 1/10 s; dispose_op 0 (NONE, leave as-is), blend_op 0 (SOURCE,
        // overwrite).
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
            // Frame 0 goes in IDAT (the PNG default image), so the APNG's first frame is the file's
            // head; later frames use fdAT.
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
