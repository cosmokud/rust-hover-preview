use super::*;

/// `MediaType::bubble_mark` per kind: whether the kind carries a playback glyph, and which of Play
/// or Pause it is when `playing`.
///
/// WHY both halves: a mark that answered only the first would draw a paused film with a play
/// triangle — the bubble saying the opposite of what the file is doing.
/// XREF: `src/ui/preview_window/media_types.rs::MediaType::bubble_mark`.
#[test]
fn a_kinds_bubble_mark_is_the_glyph_of_what_that_kind_is_doing() {
    // Playback kinds: the glyph follows `playing`.
    for kind in [MediaType::Video, MediaType::NativeVideo, MediaType::Audio] {
        assert_eq!(kind.bubble_mark(true), pin_chrome::BubbleMark::Play);
        assert_eq!(kind.bubble_mark(false), pin_chrome::BubbleMark::Pause);
        assert!(kind.bubble_mark(true).is_playback());
    }

    // Page kinds: no playback, so `playing` changes nothing.
    for kind in [MediaType::Text, MediaType::Archive, MediaType::Peazip] {
        assert_eq!(kind.bubble_mark(true), pin_chrome::BubbleMark::Page);
        assert_eq!(kind.bubble_mark(false), pin_chrome::BubbleMark::Page);
    }

    // Every other kind is a picture — including `Unplayable`, whose bubble shows the failure frame
    // itself (`MediaType::has_bubble_picture`).
    for kind in [
        MediaType::StaticImage,
        MediaType::Pdf,
        MediaType::Office,
        MediaType::Unplayable,
    ] {
        assert_eq!(kind.bubble_mark(true), pin_chrome::BubbleMark::Picture);
        assert_eq!(kind.bubble_mark(false), pin_chrome::BubbleMark::Picture);
        assert!(!kind.bubble_mark(true).is_playback());
    }
}

/// Which bubbles repaint on a clock: `bubble_bars_are_moving` is `Audio` -> true,
/// `Video`/`NativeVideo` -> `pinned_volume_level() > 0`, every other kind -> false.
///
/// A film's bars are the same process-loopback bands as a sound's, and a film at level 0 is begun
/// with no audio track on every route (mpv gets `--aid=no`; ffplay and the media engine volume 0),
/// so its bars are a flat row nothing repaints.
/// XREF: `src/ui/preview_window/pin_bubble.rs::bubble_bars_are_moving`.
#[test]
fn a_bubbles_bars_move_for_a_sound_and_for_a_film_that_is_making_one() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));

    /// Stand a `MediaType` of `kind` in `CURRENT_MEDIA`, the slot `bubble_bars_are_moving` reads.
    fn stand_media(kind: MediaType) {
        let mut media = create_loading_media(320, 240);
        media.media_type = kind;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }
    }

    // Audio: on the clock at any level — its bands are the sound's own, and a sound at level 0 is a
    // flat row rather than no row.
    stand_media(MediaType::Audio);
    with_pin(|pin| {
        pin.volume = PinVolume {
            audio: true,
            level: 0,
            ..Default::default()
        }
    });
    assert!(bubble_bars_are_moving(), "a sound's bars are its own bands");

    // Video/NativeVideo: those same bands over the film's frame, moving only while `level > 0`
    // (level 0 is played with no audio track, so there is no sound to move a bar).
    for kind in [MediaType::Video, MediaType::NativeVideo] {
        stand_media(kind);
        with_pin(|pin| {
            pin.volume = PinVolume {
                audio: false,
                level: 40,
                ..Default::default()
            }
        });
        assert!(
            bubble_bars_are_moving(),
            "a film at 40% is a film making sound"
        );

        with_pin(|pin| {
            pin.volume = PinVolume {
                audio: false,
                level: 0,
                ..Default::default()
            }
        });
        assert!(
            !bubble_bars_are_moving(),
            "a film at a level of nothing makes no sound to move a bar"
        );
    }

    // Any other kind: never on the clock, whatever the level beside it says.
    stand_media(MediaType::StaticImage);
    with_pin(|pin| {
        pin.volume = PinVolume {
            audio: false,
            level: 100,
            ..Default::default()
        }
    });
    assert!(!bubble_bars_are_moving(), "a picture's bubble never moves");

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `grab_bubble_frame` asks for the film at the pin's own playhead second (`pinned_playhead`) and at
/// the bubble circle's side (`bubble_side`), and empties `BUBBLE_FRAME` before the ask.
///
/// That still is the bubble's picture until a streamed frame lands, and the ring colour while the
/// film streams (`bubble_art`). Clearing the slot first is an invariant: a grab that never answers
/// must leave no previous film's frame in the bubble.
/// XREF: `src/ui/preview_window/pin_bubble.rs::grab_bubble_frame`.
#[test]
fn a_collapse_asks_for_a_still_of_the_film_at_the_second_the_bar_is_showing() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_still = BUBBLE_FRAME.lock().ok().and_then(|mut frame| frame.take());
    bubble_stream::stand_no_stream();

    let film = PathBuf::from("a-film-a-bubble-shows-playing.mkv");
    let mut pin = overlay_pin((100, 100, 420, 340), PinChrome::always());
    pin.path = film.clone();
    pin.transport.begun(92.5, true, false);
    stand_pin(Some(pin));

    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = Some(BubbleFrame {
            pixels: vec![1, 2, 3, 4],
            side: 44,
        });
    }

    let box_ = (300, 300, 364, 364);
    grab_bubble_frame(box_);

    let asked = take_noted_grabs();
    assert_eq!(asked.len(), 1, "a collapse asks for one still and one only");
    let (asked_film, at, side) = &asked[0];
    assert_eq!(
        asked_film, &film,
        "of the film the pin is showing, which is the one the bubble is a bubble of"
    );
    assert!(
        (92.5..93.0).contains(at),
        "at the second the pin's own bar is showing ({at}): the still is the frame the bubble goes up \
         with, and it is the picture the film is at rather than the top of the file"
    );
    assert_eq!(
        *side, 44,
        "and cut to the circle's own side on this display rather than to the square the window is \
         painted in"
    );
    assert!(
        BUBBLE_FRAME.lock().ok().and_then(|frame| frame.clone()).is_none(),
        "while the frame that was in the slot goes with the ask: a grab that never answers leaves a \
         bubble with nothing in it rather than one showing the film before this one"
    );

    bubble_stream::stand_no_stream();
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = previous_still;
    }
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A streamed film's bubble paints the live frame from `bubble_stream::latest_frame`, ringed in the
/// collapse still's `average_color`, not in the passing frame's colour.
///
/// WHY not the live frame's colour: averaging each frame changes the ring at up to
/// `bubble_stream::BUBBLE_STREAM_FPS` (25 fps) — a reading of the film rather than its colour. The
/// ring colour therefore stays fixed while frames stream, and changes only when `BUBBLE_FRAME` is
/// replaced (`keep_bubble_frame` on a pause).
/// XREF: `src/ui/preview_window/pin_bubble.rs::bubble_art`.
#[test]
fn the_frames_read_beside_a_player_are_ringed_in_the_stills_own_colour() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_still = BUBBLE_FRAME.lock().ok().and_then(|mut frame| frame.take());
    bubble_stream::stand_no_stream();

    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));
    let mut media = create_loading_media(320, 240);
    media.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // The collapse still as `grab_bubble_frame` leaves it: one BGRA colour (`ImageFrame` UNIT:
    // straight-alpha BGRA), at the circle's side, so the ring colour is that colour and nothing else.
    let side = 44u32;
    let still = [40u8, 90, 160, 255]
        .iter()
        .cycle()
        .take(side as usize * side as usize * 4)
        .copied()
        .collect::<Vec<u8>>();
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = Some(BubbleFrame {
            pixels: still,
            side,
        });
    }

    // The frame a stream would have read, a different colour from the still: the picture is the
    // live frame and the ring is the still's.
    let live = [7u8, 200, 30, 255]
        .iter()
        .cycle()
        .take(side as usize * side as usize * 4)
        .copied()
        .collect::<Vec<u8>>();
    bubble_stream::stand_live_frame(Some((live.clone(), side)));

    match bubble_art(side).0 {
        BubbleArtOwned::Picture(pixels, picture_side, _, ring) => {
            assert_eq!(
                pixels, live,
                "what is inside the circle is the frame the stream read, not the still it began from"
            );
            assert_eq!(picture_side, side);
            assert_eq!(
                ring,
                Some([160, 90, 40]),
                "and the ring is the still's own colour, in a palette's order — one colour for as \
                 long as the bubble stands rather than the average of every frame that passes"
            );
        }
        _ => panic!("a film being streamed is a picture in the bubble"),
    }

    // With no stream frame, the still is the picture and `ring` is `None`: `paint_bubble` derives the
    // ring from the picture's own `average_color`, the same colour the live case passed in
    // (`pin_bubble::BubbleArtOwned::Picture`).
    bubble_stream::stand_live_frame(None);
    match bubble_art(side).0 {
        BubbleArtOwned::Picture(_, _, _, ring) => assert_eq!(ring, None),
        _ => panic!("a film with no stream and a still in hand shows the still"),
    }

    bubble_stream::stand_no_stream();
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = previous_still;
    }
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}
