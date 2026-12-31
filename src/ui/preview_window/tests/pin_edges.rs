use super::*;

/// Sound picked into a pin: `pin_update_content_measured`'s audio arm
/// (`src/ui/preview_window/pin_swap.rs`) -> `media_dimensions` -> `audio_box`
/// (`src/ui/preview_window/dimensions.rs`), probe off-thread. CONTRACT: probe in flight
/// (`measure_waiting`) -> `PinBox::Waiting`; unplayable -> `None` (pin keeps its file); measured
/// `Some(shape)` -> `PinBox::Measured(centred_at(shape, pin_swap_centre(space)))`.
#[test]
fn a_sound_picked_into_a_pin_is_the_wait_for_its_probe_until_that_has_answered() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-sound");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let space = PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound: None,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    // `MeasureScope::Room` key `audio_box` holds under: `audio_box_room(bounds,
    // current_audio_scale(), 96)` plus theme/font percent from `current_audio_options()`.
    let scope = {
        let options = current_audio_options();
        let room = audio_box_room(bounds, current_audio_scale(), 96);
        MeasureScope::Room {
            cap_width: room.width,
            cap_height: room.height,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            theme: options.theme,
            font_scale_percent: options.font_scale_percent,
        }
    };

    // Measured sound: track remembered, card box 240x200 held for the scope (hover's state).
    // Pin box (760,440,1160,640) centre (960,540) -> `Measured(centred_at(...))`.
    let playable = folder.join("song.mp3");
    std::fs::write(
        &playable,
        b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00",
    )
    .expect("a written file");
    audio_track::remember(
        &playable,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("MP3".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(192_000),
            duration: Some(180.0),
        },
    );
    hold_box(
        &playable,
        &file_version(&playable),
        &scope,
        Some((240, 200)),
    );

    let card_box = centred_at((240, 200), (960, 540));

    assert_eq!(
        pin_update_content(space, &playable, bounds, 96, TEST_SCREEN_HEIGHT),
        Some(PinBox::Measured(card_box)),
        "a measured card is drawn at its own size rather than at the box the pin has"
    );

    // Other pin box (100,100,500,400), bound Some(400): card ignores both; centre (300,250).
    let after_a_picture = PinSwapSpace {
        current: (100, 100, 500, 400),
        bound: Some(400),
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    assert_eq!(
        pin_update_content(after_a_picture, &playable, bounds, 96, TEST_SCREEN_HEIGHT),
        Some(PinBox::Measured(centred_at((240, 200), (300, 250)))),
        "the box and the bound another file left are no size for a card"
    );

    // Audio is `PinFrame::None` (no maximize); the audio arm runs before `space.maximized`, so
    // the card still centres on pin centre (960,540). `restore` is carried by
    // `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts` for the next file.
    let maximized = PinSwapSpace {
        current: (0, 30, 1920, 1050),
        bound: Some(1400),
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: true,
        room: bounds,
    };

    assert_eq!(
        pin_update_content(maximized, &playable, bounds, 96, TEST_SCREEN_HEIGHT),
        Some(PinBox::Measured(card_box)),
        "a maximized window is given a card's own box like any other"
    );

    // `hold_box(..., None)` holds the measure answer -> `pin_update_content` is `None` (pin keeps
    // its file). `audio_track::remember` (`src/readers/audio_track.rs`) never stores a negative:
    // `probed` stays `Probed::NotAsked`, so a later hover re-asks rather than caching failure.
    let silent = folder.join("silence.mp3");
    std::fs::write(&silent, b"ID3\x04\x00\x00\x00\x00\x00\x00\x20\x00\x00\x00")
        .expect("a written file");
    hold_box(&silent, &file_version(&silent), &scope, None);

    assert_eq!(
        pin_update_content(space, &silent, bounds, 96, TEST_SCREEN_HEIGHT),
        None,
        "a file no engine here plays has no card"
    );
    assert_eq!(
        audio_track::probed(&silent),
        audio_track::Probed::NotAsked,
        "and the read that found nothing left it a file nothing has answered for"
    );

    // Unmeasured sound: `measured_off_the_tick` spawns the measure and returns its wait box;
    // `measure_waiting(path)` true -> `PinBox::Waiting`.
    let fresh = folder.join("unheard.mp3");
    std::fs::write(&fresh, b"ID3\x04\x00\x00\x00\x00\x00\x00\x30\x00\x00\x00")
        .expect("a written file");

    assert_eq!(
        pin_update_content(space, &fresh, bounds, 96, TEST_SCREEN_HEIGHT),
        Some(PinBox::Waiting),
        "a sound no probe has answered for is a wait"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Kinds that keep their own box (`src/ui/preview_window/pin_swap.rs::pin_keeps_its_box_of`:
/// app-painted text, archive/PeaZip listings; sound cards share the predicate only for the
/// bound) lay out in `space.room` at their kind scale (`Percent(100)` for text), re-centred on
/// `pin_swap_centre`, never fitted into `bound` and deriving no bound. Sound cards likewise
/// centre their measured box.
#[test]
fn a_text_file_picked_into_a_pin_is_laid_out_in_the_room_and_not_fitted_into_the_bound() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-text");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("notes.txt");
    std::fs::write(&path, b"one line\nand another\n").expect("a written file");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };

    // Hold the page box as `text_box` measures it off-thread (`text_box_room` +
    // `current_text_options` + `text_preview::measure`); `Some(page)` -> swap sees an answer.
    let (cap_width, cap_height) = text_box_room(bounds);
    let options = current_text_options();
    let page = text_preview::measure(&path, cap_width, cap_height, TEST_SCREEN_HEIGHT, options);
    hold_box(
        &path,
        &file_version(&path),
        &MeasureScope::Room {
            cap_width,
            cap_height,
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            theme: options.theme,
            font_scale_percent: options.font_scale_percent,
        },
        page,
    );

    let space = |bound| PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    let laid_out = |bound| {
        let Some(PinBox::Measured(laid_out)) =
            pin_update_content(space(bound), &path, bounds, 96, TEST_SCREEN_HEIGHT)
        else {
            panic!("a page of text was not laid out");
        };
        laid_out
    };

    // Same box for bound Some(400) and Some(1600): keeps-its-box ignores `space.bound`.
    let small = laid_out(Some(400));
    let large = laid_out(Some(1600));

    assert_eq!(
        small, large,
        "the box the file before it left was used as the ceiling for a page of text anyway"
    );
    assert_ne!(
        small,
        space(Some(400)).current,
        "the page kept the box the pin already had rather than being laid out for itself"
    );

    // Laid-out box keeps the pin centre (960,540); size changes about the middle.
    assert_eq!(
        (small.0 + small.2) / 2,
        (space(None).current.0 + space(None).current.2) / 2,
        "the window moved off the place it stood rather than changing size about its middle"
    );
    assert_eq!(
        (small.1 + small.3) / 2,
        (space(None).current.1 + space(None).current.3) / 2
    );

    // CONTRACT: derives no bound (`pin_bound_after(None, true, small) == None`); a carried bound
    // passes through unchanged (`pin_bound_after(Some(b), true, _) == Some(b)` — next test).
    assert_eq!(pin_bound_after(None, true, small), None);

    let _ = std::fs::remove_dir_all(&folder);
}

/// `pin_bound_after` (`src/ui/preview_window/pin_swap.rs`) contract: carried bound returned
/// unchanged; with none, keeps-its-box (`true`) derives `None`, first shaped file (`false`)
/// locks `max(width, height).max(1)` of its content box.
#[test]
fn a_pin_taken_up_on_a_file_drawn_to_its_box_takes_a_bound_from_the_first_shaped_file() {
    // Synthetic boxes: page (0,0,300,900), card (100,200,500,400); stand for keeps-its-box kinds
    // (`true`) or a shaped file's measured box (`false`).
    let page = (0, 0, 300, 900);
    let card = (100, 200, 500, 400);

    // First pin on a keeps-its-box file: no derived bound.
    assert_eq!(pin_bound_after(None, true, card), None);

    // Another keeps-its-box box (300x900): unbound stays unbound.
    assert_eq!(pin_bound_after(None, true, page), None);

    // Shaped file (`false`) box (0,0,300,900): bound = longest side 900.
    assert_eq!(pin_bound_after(None, false, page), Some(900));

    // Carried bound Some(800) is never rewritten (both `false` and `true` cases).
    assert_eq!(pin_bound_after(Some(800), false, page), Some(800));
    assert_eq!(pin_bound_after(Some(800), true, card), Some(800));
}

/// Swap from a sound card (400x200, no bound) to a 4:3 picture: `pin_swap_room(None)` is the
/// display room (work area 1920x1080 less 30-px caption = 1920x1050) centred on pin centre
/// (960,540) -> (0,15,1920,1065); card's 400 px is no ceiling. `pin_update_box(room,
/// (4000,3000), FitToScreen)` -> 1400x1050 at (260,15,1660,1065); `pin_bound_after(None,
/// false, content)` -> `Some(1400)`; next `pin_swap_room` is that square cut to room (1400x1050).
#[test]
fn a_picture_shown_to_a_sound_pin_fills_the_room_and_takes_the_bound() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    // Sound-card pin box (400x200) at the display centre (960,540), no bound.
    let space = PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound: None,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    // No bound -> work area less 30-px caption (1920x1050), centred on pin centre:
    // (0,15,1920,1065).
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!(room, (0, 15, 1920, 1065));

    // 4:3 (4000x3000) FitToScreen into 1920x1050: 1400x1050 at (260,15,1660,1065); bound 1400.
    let content = pin_update_box(room, (4000, 3000), PreviewScale::FitToScreen);
    assert_eq!(content, (260, 15, 1660, 1065));
    assert_eq!(pin_bound_after(None, false, content), Some(1400));

    // Next swap room with bound Some(1400): width 1400, height min(1400, 1050) = 1050.
    let next = PinSwapSpace {
        current: content,
        bound: Some(1400),
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    let next_room = pin_swap_room(next, bounds, 96);
    assert_eq!(
        (next_room.2 - next_room.0, next_room.3 - next_room.1),
        (1400, 1050)
    );
}

/// `box_is_the_wait` (`src/ui/preview_window/pin_swap.rs`) matches only
/// `(WAITING_BOX, WAITING_BOX)` (36x36).
/// `pin_swap_awaits` treats it as a wait only while `measure_waiting(path)` or
/// `video_probe_due(&HoverFacts::read(path))`: a real 36x36 file is a size, and a placeholder
/// with nothing running behind it would wait forever.
#[test]
fn a_placeholder_box_is_a_wait_only_while_a_read_is_running_for_it() {
    let path = std::env::temp_dir()
        .join("rust-hover-preview-wait-tests")
        .join("waited-page.pdf");
    let wait = (office_preview::WAITING_BOX, office_preview::WAITING_BOX);

    assert!(box_is_the_wait(wait));
    assert!(
        !box_is_the_wait((1920, 1080)),
        "a box of a file's own shape is not the wait for one"
    );

    // No measure in flight and no due video probe: a 36x36 box is a real size, not a wait.
    assert!(!pin_swap_awaits(&path, wait));

    // `begin_measure` marks a read in flight: 36x36 now a wait, 1920x1080 still not.
    begin_measure(&path);
    assert!(pin_swap_awaits(&path, wait));
    assert!(
        !pin_swap_awaits(&path, (1920, 1080)),
        "a box that is the file's own is not the wait, however a read is going"
    );

    end_measure(&path);
    assert!(
        !pin_swap_awaits(&path, wait),
        "a placeholder nothing is reading behind is a size that never changes, and a wait on \
             it would never end"
    );
}

/// Same drag with chrome drawn over the media (`overlay = true`; `pin_overlay_chrome` is true
/// for non-engine `PinFrame::Shaped` kinds — pictures, films, preview-mode PDF, ... — and for
/// `EngineSvg`/`EngineFont` pages that do not run): the window box is the media box, so
/// `pinned_window_box_of`/`content_box_of` add no caption or transport band and
/// `resize_pinned_content` returns the media box either way.
#[test]
fn a_resize_of_a_pin_whose_chrome_is_over_its_media_has_no_room_to_leave() {
    let edge = edge(false, false, true, false);

    // `content_box_of`: overlay=false adds then subtracts the 30-px caption, overlay=true is
    // unchanged -> both yield media box (400,225,1000,675). Measuring the next drag from a
    // caption-inclusive window box would grow the picture a caption band per gesture.
    let media = (400, 300, 800, 600);
    let plain = dragged_from(media, PinFrame::Shaped, edge, 200, 0);
    let over = dragged_overlay(media, PinFrame::Shaped, edge, 200, 0, true);
    assert_eq!(plain, (400, 225, 1000, 675));
    assert_eq!(
        over, plain,
        "the window is the media and nothing is added to it"
    );

    // Zero-delta drags repeated 8 times: the box must not move.
    let mut box_ = over;
    for _ in 0..8 {
        box_ = dragged_overlay(box_, PinFrame::Shaped, edge, 0, 0, true);
    }
    assert_eq!(box_, over, "a drag of nothing changes nothing");

    // Grow to 600x450 + 200 wide: 800x600 at (400,150,1200,750); aspect stays 4:3.
    let grown = dragged_overlay(over, PinFrame::Shaped, edge, 200, 0, true);
    assert_eq!(grown, (400, 150, 1200, 750));
    assert_eq!(
        (grown.2 - grown.0) as f64 / (grown.3 - grown.1) as f64,
        4.0 / 3.0,
        "the media keeps its shape"
    );
}

/// Inward drags shrink a shaped 400x300 box (4:3) from all four edges and two opposite corners in
/// the 1200x900 room (aspect kept, opposite edge fixed); boxes pin `resize_pinned_content`.
#[test]
fn a_pinned_window_is_pulled_smaller_from_every_edge_and_corner() {
    assert_eq!(
        dragged(edge(false, false, true, false), -100, 0),
        (400, 337, 700, 562),
        "the right edge pulled in"
    );
    assert_eq!(
        dragged(edge(true, false, false, false), 100, 0),
        (500, 337, 800, 562),
        "the left edge pulled in"
    );
    assert_eq!(
        dragged(edge(false, false, false, true), 0, -75),
        (450, 300, 750, 525),
        "the bottom edge pulled in"
    );
    assert_eq!(
        dragged(edge(false, true, false, false), 0, 75),
        (450, 375, 750, 600),
        "the top edge pulled in"
    );
    assert_eq!(
        dragged(edge(false, false, true, true), -100, -75),
        (400, 300, 700, 525),
        "the bottom-right corner pulled in"
    );
    assert_eq!(
        dragged(edge(true, true, false, false), 100, 75),
        (500, 375, 800, 600),
        "the top-left corner pulled in"
    );
}

/// Box (100,-100,500,200) above `room.top`: `resize_pinned_content`'s `top_is_past_the_room`
/// drops the top ceiling while outside, so a top-edge drag grows upward (bottom held by
/// `content.3 - height`) and pulling down shrinks without collapsing.
#[test]
fn a_resize_from_a_box_past_the_top_border_grows_up_past_it() {
    let moved = (100, -100, 500, 200);

    assert_eq!(
        dragged_overlay(
            moved,
            PinFrame::Free,
            edge(false, true, false, false),
            0,
            -25,
            true
        ),
        (100, -125, 500, 200),
        "the top edge grows up past the top border with the bottom held"
    );
    assert_eq!(
        dragged_overlay(
            moved,
            PinFrame::Free,
            edge(false, true, false, false),
            0,
            25,
            true
        ),
        (100, -75, 500, 200),
        "and pulling it down shrinks the box without a jump"
    );
}

/// Box (100,90,1300,990) is 1200x900 = room size, carried partly off right/bottom. Size clamps
/// at room ceilings (unchanged); placement keeps the old line on an off-room axis
/// (`off_the_room_horizontally`/`off_the_room_vertically`) instead of centring then clamping
/// to `(room.bottom - height).max(room.top) == 0` (snap top 90 -> 0: the Maximize → drag →
/// resize jump). Only a box already filling the room on an axis meets that collapsing clamp.
#[test]
fn a_resize_from_a_dragged_maximized_box_keeps_the_dragged_place() {
    // 4:3 picture at 1200x900 fills the room, then is carried to (100, 90): partly off
    // right/bottom.
    let moved = (100, 90, 1300, 990);

    // Left edge pulled out 25: width clamps to 1200, height 900; top stays at 90 (off-room axis
    // keeps its old line), not snapped to room.top 0.
    assert_eq!(
        dragged_overlay(
            moved,
            PinFrame::Shaped,
            edge(true, false, false, false),
            -25,
            0,
            true
        ),
        moved,
        "the left edge pulled out past the room"
    );
    // Top edge pulled up 25: height clamps to 900; left stays at 100 (off-room axis), not 0.
    assert_eq!(
        dragged_overlay(
            moved,
            PinFrame::Shaped,
            edge(false, true, false, false),
            0,
            -25,
            true
        ),
        moved,
        "the top edge pulled up past the room"
    );
}

/// Same for `PinFrame::Free`: room-sized 1200x900 page carried off-room keeps its dragged
/// top/left when a grow clamps on the touched axis.
#[test]
fn a_resize_from_a_dragged_maximized_page_keeps_the_dragged_place() {
    let moved = (100, 90, 1300, 990);

    assert_eq!(
        dragged_from(
            moved,
            PinFrame::Free,
            edge(false, true, false, false),
            0,
            -25
        ),
        moved,
        "the top edge pulled up past the room"
    );
    assert_eq!(
        dragged_from(
            moved,
            PinFrame::Free,
            edge(true, false, false, false),
            -25,
            0
        ),
        moved,
        "the left edge pulled out past the room"
    );
}

/// Maximize → drag → resize keeps the dragged place on both axes. Box (100,90,1300,990) is
/// 1200x900 (4:3) carried off the room; shaped aspect forces the untouched axis to resize too.
/// Old centring-then-clamp on the untouched axis collapsed: top drag dy=25 -> 1167x875, centred
/// left 116 clamps to `1200 - 1167 = 33` (not 100); left drag dx=25 -> 1175x881, centred top 99
/// clamps to `900 - 881 = 19` (not 90). Off-room placement keeps 100/90; a guard only for an
/// unchanged size never sees this case.
#[test]
fn a_resize_of_a_maximized_box_keeps_the_dragged_place_on_both_axes() {
    // Room-sized 4:3 picture (1200x900) carried to (100, 90).
    let moved = (100, 90, 1300, 990);

    // Every edge and the bottom-right corner (+25 on the dragged axis); shaped 4:3 keeps aspect.
    let cases: [(&str, PinResize, i32, i32); 5] = [
        ("top", edge(false, true, false, false), 0, 25),
        ("bottom", edge(false, false, false, true), 0, 25),
        ("left", edge(true, false, false, false), 25, 0),
        ("right", edge(false, false, true, false), 25, 0),
        ("bottom-right", edge(false, false, true, true), 25, 25),
    ];
    for (name, e, dx, dy) in cases {
        let got = dragged_overlay(moved, PinFrame::Shaped, e, dx, dy, true);
        // Untouched axis keeps the line the drag left it at (snapping centred then clamped).
        if !(e.left || e.right) {
            assert_eq!(got.0, moved.0, "the left line moves on a {name} drag");
        }
        if !(e.top || e.bottom) {
            assert_eq!(got.1, moved.1, "the top line moves on a {name} drag");
        }
    }

    // Free frame: edges resize one axis; same check on the untouched axis.
    for (name, e, dx, dy) in [
        ("top", edge(false, true, false, false), 0i32, 25i32),
        ("left", edge(true, false, false, false), 25i32, 0i32),
    ] {
        let got = dragged_overlay(moved, PinFrame::Free, e, dx, dy, true);
        if !(e.left || e.right) {
            assert_eq!(got.0, moved.0, "a page's left line moves on a {name} drag");
        }
        if !(e.top || e.bottom) {
            assert_eq!(got.1, moved.1, "a page's top line moves on a {name} drag");
        }
    }
}

/// A drag cannot take the media past the room; a shaped box keeps aspect against the room
/// ceiling (one share on both axes before placement), never cut per-axis afterwards.
#[test]
fn a_drag_is_stopped_by_the_room_rather_than_cut_by_it() {
    // (400,0,800,300) flush with top, right edge +600: ceiling width 400 + 400 = 800 -> shaped
    // 800x600; top centring -150 clamps to 0 -> (400,0,1200,600), still 4:3.
    let at_the_top = (400, 0, 800, 300);
    let content = dragged_from(
        at_the_top,
        PinFrame::Shaped,
        edge(false, false, true, false),
        600,
        0,
    );
    assert_eq!(content, (400, 0, 1200, 600));
    assert_eq!(
        (content.2 - content.0) as f64 / (content.3 - content.1) as f64,
        400.0 / 300.0,
        "and what it grew to is still the shape of the media"
    );

    // Corner right+bottom +10_000: share scales 4:3 to ceiling 800x600 at (400,300) ->
    // (400,300,1200,900).
    let content = dragged_from(
        (400, 300, 800, 600),
        PinFrame::Shaped,
        edge(false, false, true, true),
        10_000,
        10_000,
    );
    assert_eq!(content, (400, 300, 1200, 900));
}

/// `pin_resize_edge` (`src/ui/preview_window/pin_lifecycle.rs`) bands a 600x430 window (600x400
/// content + 30-px caption): `border` = 8 logical px (8 px at 96 dpi), corner squares = 8 + 4
/// = 12 px; interior and outside points answer `None`.
#[test]
fn a_pinned_window_says_which_of_its_edges_a_point_is_on() {
    let pin = PinnedPreview {
        path: PathBuf::from("picture.png"),
        hover_facts: None,
        info: PinInfo::default(),
        bound: Some(600),
        content: (100, 100, 700, 500),
        zoom: Some(PinZoom::filling((100, 100, 700, 500))),
        restore: None,
        dpi: 96,
        screen_height: TEST_SCREEN_HEIGHT,
        audio_scale: None,
        transport_bar: false,
        transport_live: false,
        frame: PinFrame::Shaped,
        overlay: false,
        hides_chrome: false,
        caption: pinned_caption_height(96, None),
        chrome: PinChrome::always(),
        collapsed: false,
        bubble_pause: None,
        bubble_run: false,
        hovered: None,
        pressed: None,
        last_press: None,
        tooltip: PinTooltip::default(),
        dragging: None,
        transport: PinTransport::default(),
        volume: PinVolume::default(),
        transport_animated: false,
        transport_controllable: false,
        fps: PinFps::default(),
        audio_hovered: None,
        audio_pressed: None,
        audio_window_buttons: false,
        audio_facts_hovered: false,
        audio_facts_rect: None,
        menu: PinMenu::default(),
    };
    let (width, height) = pin.window_size();

    // Side bands at the middle of each side.
    assert_eq!(
        pin.resize_edge(2, height / 2),
        Some(edge(true, false, false, false))
    );
    assert_eq!(
        pin.resize_edge(width - 2, height / 2),
        Some(edge(false, false, true, false))
    );
    assert_eq!(
        pin.resize_edge(width / 2, 2),
        Some(edge(false, true, false, false))
    );
    assert_eq!(
        pin.resize_edge(width / 2, height - 2),
        Some(edge(false, false, false, true))
    );

    // All four corners; the top two overlap the caption band (top-right also overlaps Close),
    // and `pinned_press_on` asks the frame edge before the caption arm so both stay resize
    // zones.
    assert_eq!(pin.resize_edge(2, 2), Some(edge(true, true, false, false)));
    assert_eq!(
        pin.resize_edge(width - 2, 2),
        Some(edge(false, true, true, false))
    );
    assert_eq!(
        pin.resize_edge(2, height - 2),
        Some(edge(true, false, false, true))
    );
    assert_eq!(
        pin.resize_edge(width - 2, height - 2),
        Some(edge(false, false, true, true))
    );

    // (10,10) is inside the 12-px corner square, outside both 8-px side bands -> corner flags.
    assert_eq!(
        pin.resize_edge(10, 10),
        Some(edge(true, true, false, false)),
        "inside the corner's band"
    );

    // Interior points off every band: centre, (40,40), (40,height/2), (width/2,40) -> None (all
    // in the media band; caption is rows 0..30).
    assert_eq!(pin.resize_edge(width / 2, height / 2), None);
    assert_eq!(pin.resize_edge(40, 40), None);
    assert_eq!(pin.resize_edge(40, height / 2), None);
    assert_eq!(pin.resize_edge(width / 2, 40), None);

    // Outside the box (`x < 0 || y < 0 || x >= width || y >= height`) -> None, checked before
    // band arithmetic; without the guard (-1, h/2) hit left and (w, h/2) right (a press on a
    // menu panel outside the card used to resize it).
    for (x, y) in [
        (-1, height / 2),
        (width, height / 2),
        (width / 2, -1),
        (width / 2, height),
        (-50, -50),
        (width + 50, height + 50),
    ] {
        assert_eq!(
            pin.resize_edge(x, y),
            None,
            "({x}, {y}) is outside the window and on no edge"
        );
    }
}

/// `pinned_engine_press_action` (`src/ui/preview_window/pin_drag.rs`) maps a press on the
/// engine's document window to the pin-window drag action: `Resize` on a `pin_resize_edge` hit
/// when `frame != PinFrame::None`, else `Move`. `settle_pinned_engine_press` reads
/// `cursor_screen_point()` (screen px, not a message); the pin window origin is subtracted
/// before `pin_resize_edge`. The engine band covers left/right/bottom edges; the top strip is
/// the caption.
#[test]
fn a_press_on_the_engines_window_begins_the_drag_its_place_means() {
    // Pin window box (100,100,700,500) = 600x400; caption is the top ~30 px, engine window is
    // below it at full width; all points below are below the caption.
    let window = (100, 100, 700, 500);
    let action_at =
        |x: i32, y: i32| pinned_engine_press_action(window, 96, PinFrame::Shaped, (x, y));
    let edge_of = |action: PinDragAction| match action {
        PinDragAction::Resize(edge) => Some(edge),
        PinDragAction::Move | PinDragAction::Pan { .. } => None,
    };

    // Interior (400,300) -> Move (window body handle).
    assert!(matches!(action_at(400, 300), PinDragAction::Move));

    // Left (100,300), right (699,300), bottom (400,499), left+bottom corner (100,499) ->
    // Resize via the same `pin_resize_edge` the window procedure uses.
    assert_eq!(
        edge_of(action_at(100, 300)),
        Some(edge(true, false, false, false)),
        "the left edge"
    );
    assert_eq!(
        edge_of(action_at(699, 300)),
        Some(edge(false, false, true, false)),
        "the right edge"
    );
    assert_eq!(
        edge_of(action_at(400, 499)),
        Some(edge(false, false, false, true)),
        "the bottom edge"
    );
    assert_eq!(
        edge_of(action_at(100, 499)),
        Some(edge(true, false, false, true)),
        "and a corner of two of them"
    );

    // One past right/bottom (700,300), (400,500): outside box -> `pin_resize_edge` None -> Move.
    assert!(matches!(action_at(700, 300), PinDragAction::Move));
    assert!(matches!(action_at(400, 500), PinDragAction::Move));

    // (109,300) is 9 px from the left edge, (400,490) 10 px from the bottom edge: both outside
    // the 8-px band (`PIN_RESIZE_BORDER_PIXELS` logical px at 96 dpi) -> Move; same band
    // `pinned_press_on` uses.
    assert!(matches!(action_at(109, 300), PinDragAction::Move));
    assert!(matches!(action_at(400, 490), PinDragAction::Move));

    // `PinFrame::None` (sound card): skips the edge check entirely -> Move even on the edge.
    let card = |x: i32, y: i32| pinned_engine_press_action(window, 96, PinFrame::None, (x, y));
    assert!(matches!(card(100, 300), PinDragAction::Move));
    assert!(matches!(card(400, 300), PinDragAction::Move));
}

/// Border strokes on the production road (`begin_pin_drag` records `PinDrag`; `apply_pin_drag`
/// applies it): the held edge lands under the hand (or at the room clamp), opposite edge fixed.
///
/// Stood in: press-start window box (`PinDrag.window` = `pin.window_box()`, not a live HWND's
/// `PinWindow::window_box`) and pointer travel (`from = cursor - dx`, since `apply_pin_drag`
/// reads the live cursor). Result is read back off the pin (`pin.window_box()`), the placed box.
///
/// WHY left border: placement is `left = content.2 - width`, so any width clamp (room, aspect,
/// `PIN_MIN_MEDIA_PIXELS` floor) moves `left` off the hand, while a right-edge stroke keeps
/// `content.0` and hides the bug. Both borders are asked at the same deltas and both clamps
/// (room edge, smallest box); landing elsewhere is the reported "magnet".
#[test]
fn a_left_border_and_a_right_border_stroke_each_land_the_edge_where_the_hand_put_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // `room = work_area_at(100, 100)` (production `resize_pinned_window` asks at the dragged
    // content's centre; same display). Overlay pin -> `pinned_room` returns the work area
    // unchanged. Start box 400x300 (4:3) well inside it.
    let room = work_area_at(100, 100);
    let start = (
        room.left + 400,
        room.top + 300,
        room.left + 800,
        room.top + 600,
    );
    let floor = logical_px(96, PIN_MIN_MEDIA_PIXELS).max(8);

    // Cases: left/right ±delta out/in, and left -10_000 into the room clamp (`Some(room.left)`).
    // Held edge lands at `kept + by` (or the clamp line); opposite edge stays at `kept`.
    let cases: [(&str, PinResize, i32, i32, Option<i32>); 5] = [
        (
            "left border pulled out",
            edge(true, false, false, false),
            -200,
            start.2,
            None,
        ),
        (
            "right border pulled out",
            edge(false, false, true, false),
            200,
            start.0,
            None,
        ),
        (
            "left border pulled in",
            edge(true, false, false, false),
            100,
            start.2,
            None,
        ),
        (
            "right border pulled in",
            edge(false, false, true, false),
            -100,
            start.0,
            None,
        ),
        (
            "left border past the room",
            edge(true, false, false, false),
            -10_000,
            start.2,
            Some(room.left),
        ),
    ];

    for (what, edge_, dx, kept, stops_at) in cases {
        stand_a_pin_at(start);
        let (after, by) = a_border_stroke(edge_, dx);
        // `by` is the travel `apply_pin_drag` actually applied, not `dx`: it reads the live
        // machine cursor, which may move between the test's read and the pass's (see
        // `a_border_stroke`). Unclamped asserts `held + by`; the clamp is `room.left`.
        let held = if edge_.left { start.0 } else { start.2 };
        assert_eq!(
            if edge_.left { after.0 } else { after.2 },
            stops_at.unwrap_or(held + by),
            "{what}: the edge under the hand is not where the hand put it"
        );
        assert_eq!(
            if edge_.left { after.2 } else { after.0 },
            kept,
            "{what}: the edge the hand is not holding moved, which is the whole of what a resize \
             may not do"
        );
    }

    // Smallest-box clamp: floor = `logical_px(96, PIN_MIN_MEDIA_PIXELS).max(8)` = 48 px; shaped
    // 4:3 floors at height 48, width 64. Asserts held edge anchor and both axes >= floor.
    for (what, edge_, dx, kept) in [
        (
            "left border past the smallest box",
            edge(true, false, false, false),
            10_000,
            start.2,
        ),
        (
            "right border past the smallest box",
            edge(false, false, true, false),
            -10_000,
            start.0,
        ),
    ] {
        stand_a_pin_at(start);
        let (after, _) = a_border_stroke(edge_, dx);
        assert_eq!(
            if edge_.left { after.2 } else { after.0 },
            kept,
            "{what}: the edge the hand is not holding moved, which is what a clamped stroke does \
             when the box is built from the edge opposite the hand"
        );
        assert!(
            (after.2 - after.0) >= floor && (after.3 - after.1) >= floor,
            "{what}: the box stopped smaller than the smallest one a hand can take hold of"
        );
    }

    // Left -200 and right +200 give mirrored boxes: same size, each grown by applied stroke `by`.
    let left = {
        stand_a_pin_at(start);
        a_border_stroke(edge(true, false, false, false), -200)
    };
    let right = {
        stand_a_pin_at(start);
        a_border_stroke(edge(false, false, true, false), 200)
    };
    assert_eq!(
        (left.0 .2 - left.0 .0, left.0 .3 - left.0 .1),
        (right.0 .2 - right.0 .0, right.0 .3 - right.0 .1),
        "the same stroke on the other border grows the box to the same size"
    );
    assert_eq!(
        start.2 - left.0 .0,
        start.2 - start.0 - left.1,
        "the left border grew the box out to the side the hand pulled it, by the stroke"
    );
    assert_eq!(
        right.0 .2 - start.0,
        start.2 - start.0 + right.1,
        "and the right border grew it out by the same stroke the other way"
    );

    stand_pin(previous_pin);
}

/// Shaped picture pin at 400x300 with `PinZoom::filling(start)`. Right-edge stroke -100 ->
/// 300x225; `apply_pin_drag`'s Resize calls `reset_pin_zoom` -> `Some(PinZoom::filling(after))`,
/// so `begin_pin_pan` is `false` (`picture_box == client box`) and the next press carries the
/// window (`press_carries_the_pin`). A stale larger zoom would make `begin_pin_pan` pan instead.
#[test]
fn a_stroke_that_pulls_an_edge_in_leaves_a_press_carrying_the_window_rather_than_the_picture() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // `with_pin_zoom(pin, 1.0)` == `PinZoom::filling(start)`: take-up's zoom; restored on resize.
    let room = work_area_at(100, 100);
    let start = (
        room.left + 400,
        room.top + 300,
        room.left + 800,
        room.top + 600,
    );
    stand_pin(Some(with_pin_zoom(
        overlay_pin(start, PinChrome::always()),
        1.0,
    )));

    // Right border pulled 100 px in: applied box smaller than pre-stroke box.
    let (after, by) = a_border_stroke(edge(false, false, true, false), -100);
    assert_eq!(
        after.2 - after.0,
        start.2 - start.0 + by,
        "the stroke pulled the border it held in by the stroke"
    );

    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.zoom)),
        Some(PinZoom::filling(after)),
        "the picture fills the box the stroke left rather than the one its last step came from"
    );
    assert!(
        !begin_pin_pan(HWND(0x1000 as *mut _), &a_window_at(after)),
        "so the press that follows carries the window rather than panning the picture"
    );

    stand_pin(previous_pin);
}

/// Overlay-chrome film pin (`.mkv`) at `content`: `PinFrame::Shaped`, `overlay: true` (window ==
/// media, room == work area), live bar, played from 30 s of 200 s.
fn stand_a_pin_at(content: ScreenRegion) {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("a-border-stroke.mkv");
    pin.transport_bar = true;
    pin.transport_live = true;
    pin.transport.begun(30.0, true, false);
    stand_pin(Some(pin));
}

/// Arms one border stroke directly (`PinDrag` with `from = cursor - dx`, `window =
/// pin.window_box()`, `action = Resize(edge)`, `delivered: true`,
/// `carried = (i32::MIN, i32::MIN)`),
/// runs `apply_pin_drag`, returns `(pin.window_box() after, applied horizontal travel)`.
///
/// GOTCHA: `apply_pin_drag` reads the live cursor (`cursor_screen_point()`), so applied travel
/// `drag.carried.0 - drag.from.0` can differ from `dx` if the pointer moves between the test's
/// read and the pass's; assert against the returned `by`.
fn a_border_stroke(edge_: PinResize, dx: i32) -> (ScreenRegion, i32) {
    let at = cursor_screen_point().expect("the pointer is somewhere on the desktop");
    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let from = (at.0 - dx, at.1);

    with_pin(|pin| {
        pin.dragging = Some(PinDrag {
            from,
            window,
            action: PinDragAction::Resize(edge_),
            delivered: true,
            carried: (i32::MIN, i32::MIN),
        });
    });
    unsafe { apply_pin_drag(HWND(0x1000 as *mut _)) };

    // `drag.carried` = pointer `apply_pin_drag` read; `by` = applied horizontal travel from
    // `from.x`.
    let by = pin_state()
        .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
        .map(|drag| drag.carried.0 - from.0)
        .expect("the drag the stroke was applied through");

    let after = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    with_pin(|pin| pin.dragging = None);
    (after, by)
}

// `Preview Settings -> Text -> Render HTML` switch (`config.render_html`), stood by the page test
// below; guard from `src/ui/preview_window/tests/pin_keys.rs::RenderHtml`.
use super::pin_keys::RenderHtml;

/// Guard over `config.font_scale` (tray `Scaling -> Font`, `fit_reduced`: `Percent(50)` ->
/// `FitToScreenReduced(50)`); restores on `Drop` (guard pattern of `RenderHtml`).
struct FontScale(PreviewScale);

impl FontScale {
    fn stood_at(asked: PreviewScale) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = config.font_scale;
        config.font_scale = asked;

        FontScale(was)
    }
}

impl Drop for FontScale {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.font_scale = self.0;
        }
    }
}

/// Engine-drawn files (`.svg`, `.ttf`, engine-drawn `.html`: `webview_preview::draws`) get the
/// box a fresh preview takes: `own = pinned_media_box(media_dimensions(path, bounds, 96,
/// TEST_SCREEN_HEIGHT), bounds, effective_preview_scale(path, current_hover_scales()))`
/// (`src/ui/preview_window/pin_model.rs::pinned_media_box`,
/// `src/ui/preview_window/preview_scale.rs::effective_preview_scale`), centred on
/// `pin_swap_centre(space)`. With `space.bound == None`, the engine-drawn arm of
/// `pin_update_content_measured` returns `centred_at(own, pin_swap_centre(space))`.
/// WHY: these kinds answer their own shape via `media_dimensions` (`html_page_box`, `vector_box`,
/// font specimen); the old swap used the pin's room (drawing in an unrequested box, page larger
/// than its measured page box).
#[test]
fn an_engine_drawn_file_is_given_the_box_its_own_preview_takes() {
    let _room = the_room_to_itself();

    // No WebView2 runtime -> `can_draw` false, `draws` rejects all three; box is the subject here.
    if !webview_preview::can_draw() {
        return;
    }

    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(overlay_pin(
        (760, 440, 1160, 640),
        PinChrome::always(),
    )));

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-engine-box");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let drawing = folder.join("a drawing.svg");
    std::fs::write(
        &drawing,
        br#"<svg xmlns="http://www.w3.org/2000/svg" width="40" height="24"/>"#,
    )
    .expect("a written drawing");
    hold_box(
        &drawing,
        &file_version(&drawing),
        &MeasureScope::File,
        Some((40, 24)),
    );

    let specimen = folder.join("a specimen.ttf");
    std::fs::write(&specimen, b"a specimen's own bytes").expect("a written specimen");
    hold_box(
        &specimen,
        &file_version(&specimen),
        &MeasureScope::File,
        Some((1500, 1000)),
    );

    // `render_html` defaults false (`DEFAULT_RENDER_HTML`); only HTML needs it (`page_runs`);
    // SVG/font need only `can_draw`.
    let _on = RenderHtml::stood_at(true);
    let page = folder.join("a page.html");
    std::fs::write(&page, b"<!DOCTYPE html><p>a page of its own</p>").expect("a written page");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let space = |bound| PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    for path in [&drawing, &specimen, &page] {
        assert!(
            webview_preview::draws(path),
            "{} is a file the engine draws",
            path.display()
        );

        let shape =
            media_dimensions(path, bounds, 96, TEST_SCREEN_HEIGHT).expect("the file's own shape");
        let own = pinned_media_box(
            shape,
            bounds,
            effective_preview_scale(path, current_hover_scales()),
        );

        let Some(PinBox::Measured(laid_out)) =
            pin_update_content(space(None), path, bounds, 96, TEST_SCREEN_HEIGHT)
        else {
            panic!("{} was not laid out", path.display());
        };

        let box_of = |region: ScreenRegion| (region.2 - region.0, region.3 - region.1);
        assert_eq!(
            box_of(laid_out),
            own,
            "{} was not given the box its own preview takes",
            path.display()
        );
        // x centre == `pin_swap_centre(space).0`; the 30-px caption makes `pin_swap_content` ->
        // `clamp_pinned_box_within_top` push a room-tall box (`.svg` own 1800x1080) down, so y is
        // not asserted.
        assert!(
            (laid_out.0 + laid_out.2) / 2 == pin_swap_centre(space(None)).0,
            "{} was not placed about the middle of the box the pin occupies",
            path.display()
        );
        assert_ne!(
            box_of(laid_out),
            box_of(pin_swap_room(space(None), bounds, 96)),
            "{} was laid out in the pin's whole room rather than in its own box",
            path.display()
        );
    }

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// `bound` is a longest-side ceiling for later files, not the kind's share applied twice: a `ttf`
/// at `Scaling -> Font -> 50%` (`Percent(50)` -> `FitToScreenReduced(50)`) with bound = longest
/// side of its `own = pinned_media_box(shape, bounds, share)` box refits `FitToScreen` into the
/// bound square and comes out at `own` (810x540), not halved to 405x270.
/// WHY: the engine-drawn arm passes `(own.0, own.1)` + `FitToScreen` to `pin_update_box`, not
/// `share` again — the reported swap halved a 1080x720 specimen to 540x360.
#[test]
fn a_bound_does_not_halve_an_engine_drawn_file_below_the_box_its_own_preview_takes() {
    let _room = the_room_to_itself();

    if !webview_preview::can_draw() {
        return;
    }

    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(overlay_pin(
        (760, 440, 1160, 640),
        PinChrome::always(),
    )));

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-engine-bound");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let specimen = folder.join("a specimen.ttf");
    std::fs::write(&specimen, b"a specimen's own bytes").expect("a written specimen");
    hold_box(
        &specimen,
        &file_version(&specimen),
        &MeasureScope::File,
        Some((1500, 1000)),
    );

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let space = |bound| PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    // `font_scale = Percent(50)` -> `FitToScreenReduced(50)`: `own` 810x540, `whole` 1620x1080.
    let _share = FontScale::stood_at(PreviewScale::Percent(50));
    let shape =
        media_dimensions(&specimen, bounds, 96, TEST_SCREEN_HEIGHT).expect("the specimen's shape");
    let own = pinned_media_box(
        shape,
        bounds,
        effective_preview_scale(&specimen, current_hover_scales()),
    );
    let whole = pinned_media_box(shape, bounds, PreviewScale::FitToScreen);
    assert_ne!(
        own, whole,
        "the share is not in play, so there is nothing here to halve"
    );

    // `bound` = longest side of `own` (810), as `pin_bound_after(None, false, box)` stores at
    // take-up; a re-applied 50% share would show as 405x270.
    let bound = own.0.max(own.1);
    let Some(PinBox::Measured(laid_out)) = pin_update_content(
        space(Some(bound)),
        &specimen,
        bounds,
        96,
        TEST_SCREEN_HEIGHT,
    ) else {
        panic!("the specimen was not laid out");
    };

    let size = (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1);
    assert_eq!(
        size, own,
        "the bound was a share of the file's own size rather than a ceiling for it"
    );
    assert_ne!(
        size,
        (own.0 / 2, own.1 / 2),
        "the file was halved again by the bound"
    );

    // Equals `pin_swap_centre(space)` = (960,540), which here is also display centre
    // (`space.current` = (760,440,1160,640)): cannot distinguish the two, only pins the formula.
    assert_eq!(
        ((laid_out.0 + laid_out.2) / 2, (laid_out.1 + laid_out.3) / 2),
        pin_swap_centre(space(Some(bound))),
        "the window moved off the place it stood rather than changing size about its middle"
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// A bound sets the engine-drawn file's longer side either way: the `Some(bound)` arm of
/// `pin_update_content_measured` calls `pin_update_box(pin_swap_room(space, bounds, dpi), own,
/// FitToScreen)` — `own` fills the bound square (aspect kept, capped to room), never left at its
/// own size or past the bound.
/// WHY: the old arm used the bound as a ceiling only, so a small drawing stayed small. Here `own`
/// is 1080x1080 (square) / 540x1080 (tall) and bound = 1000 -> (1000,1000) / (500,1000).
#[test]
fn a_bound_fills_an_engine_drawn_file_up_as_well_as_down() {
    let _room = the_room_to_itself();

    if !webview_preview::can_draw() {
        return;
    }

    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(overlay_pin(
        (760, 440, 1160, 640),
        PinChrome::always(),
    )));

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-engine-bound-fill");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // `font_scale = Percent(100)` -> `FitToScreen` via `fit_reduced`: `own` fits the work area —
    // square 1080x1080, tall 540x1080; bound 1000 refits each to longest side 1000 ->
    // (1000,1000) / (500,1000).
    let _share = FontScale::stood_at(PreviewScale::Percent(100));
    let square = folder.join("a square.ttf");
    std::fs::write(&square, b"a specimen's own bytes").expect("a written specimen");
    hold_box(
        &square,
        &file_version(&square),
        &MeasureScope::File,
        Some((500, 500)),
    );

    let tall = folder.join("a tall specimen.ttf");
    std::fs::write(&tall, b"another specimen's own bytes").expect("a written specimen");
    hold_box(
        &tall,
        &file_version(&tall),
        &MeasureScope::File,
        Some((2000, 4000)),
    );

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let space = |bound| PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    let bound = 1000;
    for (path, filled) in [(&square, (1000, 1000)), (&tall, (500, 1000))] {
        let own = pinned_media_box(
            media_dimensions(path, bounds, 96, TEST_SCREEN_HEIGHT).expect("the file's own box"),
            bounds,
            effective_preview_scale(path, current_hover_scales()),
        );

        let Some(PinBox::Measured(laid_out)) =
            pin_update_content(space(Some(bound)), path, bounds, 96, TEST_SCREEN_HEIGHT)
        else {
            panic!("{} was not laid out", path.display());
        };

        let size = (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1);
        assert_eq!(
            size,
            filled,
            "{} was not fitted into the bound's own side, filling it",
            path.display()
        );
        assert!(
            size.0 <= bound && size.1 <= bound,
            "{} was drawn past the bound the pin carries",
            path.display()
        );
        assert_eq!(
            size.1,
            own.1 * size.0 / own.0,
            "{}'s aspect was not kept as it was fitted into the bound",
            path.display()
        );
        assert_eq!(
            size.0.max(size.1),
            bound,
            "{}'s longer side did not take the bound's side",
            path.display()
        );
    }

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// A press in an edge band belongs to the window even where a floating panel overlaps it: the
/// FPS/pace panel sits near the right end of a playing picture's bar and, in a short window,
/// `popup_from_button` floors its bottom at `panel_height` past the window bottom.
/// `pinned_press_on` asks the framed edge (`pin_resize_edge`) before `pinned_fps_press`, so the
/// edge wins; a press on the panel away from every edge still takes the pace (`PinFps::dragging`).
#[test]
fn a_press_in_the_frame_band_of_the_pace_panel_resizes_the_window() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Content 300x90, overlay pin (window height 90), transport bar on, playing. FPS button
    // (268,64)-(290,86) -> `fps_popup_from_button`: `VOLUME_PANEL_HEIGHT` (98 logical px;
    // `src/text/pin_chrome/transport.rs::VOLUME_PANEL_HEIGHT`) panel x 267..291, y 0..98
    // (`bottom = (64 - 8).max(98)`), overlapping the bottom edge band (rows 82..90).
    let content = (100, 100, 400, 190);
    let mut pin = with_pin_zoom(overlay_pin(content, PinChrome::always()), 1.0);
    pin.transport_bar = true;
    pin.transport_animated = true;
    pin.fps.open = true;
    pin.fps.detected = 24.0;
    let panel = pinned_fps_panel(&pin)
        .expect("a picture that plays carries a pace panel")
        .panel;
    let (_, height) = pin.window_size();
    stand_pin(Some(pin));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(300, 90);
        media.media_type = MediaType::AnimatedGif;
        *current = Some(media);
    }

    let hwnd = HWND(0x1000 as *mut _);
    // `RecordedPinWindow::with(pointer, window_box)` stands in for the live `PinWindow`
    // (`src/ui/preview_window/pin_window/window.rs::PinWindow`).
    let window = RecordedPinWindow::with(
        hwnd.0 as isize,
        Some((content.0 + 2, content.1 + 2)),
        Some(content),
    );
    let at = |x: i32, y: i32| {
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.resize_edge(x, y)))
            .expect("a pin standing")
    };
    let pace = pin_fps_pace();

    // x = panel centre 279, y = 88: inside the panel (0..98) and the bottom band (82..90).
    let (x, y) = ((panel.left + panel.right) / 2, height - 2);
    assert!(
        x >= panel.left && x < panel.right && y >= panel.top && y < panel.bottom,
        "the point is inside the panel as well: {panel:?}"
    );
    assert_eq!(
        at(x, y),
        Some(PinResize {
            left: false,
            top: false,
            right: false,
            bottom: true,
        }),
        "and it is on the window's bottom edge"
    );
    let answered = unsafe { pinned_press_on(hwnd, x, y, &window) };
    assert!(answered, "the press is answered");
    assert!(
        matches!(
            pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging)),
            Some(PinDrag {
                action: PinDragAction::Resize(edge),
                ..
            }) if edge.bottom && !edge.left && !edge.top && !edge.right
        ),
        "and it begins the resize of the bottom edge rather than a drag of the pace"
    );
    assert!(!pin_fps_dragging(), "the knob is not taken hold of");
    assert_eq!(pin_fps_pace(), pace, "and the pace is left where it was");

    // Clear `pin.dragging` before the second press so its result is read from that press alone.
    with_pin(|pin| pin.dragging = None);
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
            .is_none(),
        "nothing is carried before the second press"
    );

    // Same panel off every edge: x = 279, y = panel.top + 40 = 40 (panel.top 0); off all bands
    // -> `pinned_fps_press` takes the pace, `pin_fps_dragging()` true, no window drag.
    let (x, y) = ((panel.left + panel.right) / 2, panel.top + 40);
    assert_eq!(at(x, y), None, "a point of the panel off the frame");
    assert!(
        unsafe { pinned_press_on(hwnd, x, y, &window) },
        "the press is answered"
    );
    assert!(pin_fps_dragging(), "and the knob is taken hold of");
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
            .is_none(),
        "with no drag of the window begun"
    );

    with_pin(|pin| {
        pin.fps.dragging = false;
        pin.fps.held = None;
    });
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}
