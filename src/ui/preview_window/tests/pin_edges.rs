use super::*;

/// The rule a sound picked into a pin lives or dies by: the card is built from what the machine
/// has for the file, and that verdict is a *probe* — a source reader, or an `ffprobe` run, both
/// of them felt — so what a pin is owed for one is the probe rather than a card that cannot be
/// built yet. The probe's own two answers are the branches beside it: a file the machine will
/// not play is no preview at all, and one it plays is the card at its own size, laid out at the
/// box the card's own measure came out at rather than at the box the pin is standing in (see
/// `pin_update_content` and `audio_box`).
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

    // What the measure a card is asked for is keyed by, so that an answer can be held for a
    // file the way the measure thread would have held it: the room the Audio
    // Scaling setting gives the display, which is the room the card is laid
    // out over (see `audio_box_room`).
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

    // A playable sound whose card has been measured, which is the state a hover leaves the file
    // in: the card is drawn at its own size, in the middle of the box the pin has.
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

    // And the box another file left — a picture's, with the bound its take-up wrote — is no
    // size for a card either, nor is the card put where the display would put it: what comes
    // back is the card box in the middle of the pin's own, wherever the pin is standing.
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

    // A maximize is no part of it either: a card offers no maximize to stay in, so a swap to
    // one takes the card's own box even where the window is maximized — and the maximize the
    // window was in is a state about the window, which the take-up carries for the file after
    // the card (see `take_up_pinned_window`).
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

    // A file nothing here can read is a file nothing has answered for, and that is no preview at
    // all: there is no card to swap in, so the pin keeps the file it is showing. A read that found
    // nothing is not held, so the hover after this one asks again rather than being told by an
    // emptiness that the file can never be played (see `audio_track::remember`).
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

    // And a sound nothing has looked at yet is the wait for the probe that would say which of
    // the two it is — started by the measure this call takes, and answered on the thread it
    // runs on.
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

/// A file drawn to whatever box it is given is laid out in the room rather than fitted into the
/// bound, which is what a sound's card is already given: the bound is a size some *other* file
/// came out at, and neither a page of text nor a card is drawn to that or fitted into it. The
/// window keeps the place it stands on the display and only its size changes about the middle of
/// it (see `pin_keeps_its_box`).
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

    // The page's box, held where the measure a hover takes off the preview thread would leave
    // it: what a swap lays out is an answer rather than the wait for one (see `text_box`).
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

    // The bound of the file before it is no ceiling for this one, and what says so is that the
    // box comes out the same whatever that bound is: a page of text is measured against the
    // room it is drawn in, so the number a picture left behind has nothing to say about it.
    // Under the bound it would have been fitted into, the two boxes below differ by all of it.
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

    // The middle is the pin's own: a window the hand has moved keeps its place on the display
    // while it changes size about it.
    assert_eq!(
        (small.0 + small.2) / 2,
        (space(None).current.0 + space(None).current.2) / 2,
        "the window moved off the place it stood rather than changing size about its middle"
    );
    assert_eq!(
        (small.1 + small.3) / 2,
        (space(None).current.1 + space(None).current.3) / 2
    );

    // And it neither takes a bound nor gives one: a box laid out in the room is a size the file
    // was drawn to and no ceiling for the files after it (see `pin_bound_after`).
    assert_eq!(pin_bound_after(None, true, small), None);

    let _ = std::fs::remove_dir_all(&folder);
}

/// The bound a pin has once the file just taken up is on screen, which is the rule a pin that
/// follows a listing lives or dies by: one the window already has is carried over untouched, a
/// pin that has none keeps none while the file on screen is drawn to its own box, and the first
/// file with a shape of its own locks the longest side of the box it came out at (see
/// `pin_bound_after`).
#[test]
fn a_pin_taken_up_on_a_file_drawn_to_its_box_takes_a_bound_from_the_first_shaped_file() {
    // The boxes two of those kinds leave: a short page of text and a sound's card, both small
    // and neither of them a size anything was asked to fit inside.
    let page = (0, 0, 300, 900);
    let card = (100, 200, 500, 400);

    // A first pin on one of them: no bound.
    assert_eq!(pin_bound_after(None, true, card), None);

    // Another of them following it leaves the pin unbound still, however much of a side that
    // one happens to have.
    assert_eq!(pin_bound_after(None, true, page), None);

    // The first file with a shape of its own takes the longest side of the box it came out at —
    // here the 900 the tall page left, which is the size this window has shown it can hold.
    assert_eq!(pin_bound_after(None, false, page), Some(900));

    // And a bound the window already has is never rewritten: not by another shaped file, and
    // not by one drawn to its own box, which keeps the box it is given.
    assert_eq!(pin_bound_after(Some(800), false, page), Some(800));
    assert_eq!(pin_bound_after(Some(800), true, card), Some(800));
}

/// The case the rule above is for: a pin taken up on a sound's card — a 400 by 200 box with no
/// size of a file in it — shown a picture. The picture is laid out against the room the display
/// has at the scale its kind names rather than inside the card's box, and the side that comes
/// out of it is the bound the files after it are fitted into (see `pin_bound_after`).
#[test]
fn a_picture_shown_to_a_sound_pin_fills_the_room_and_takes_the_bound() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    // The card the pin went up on, in the middle of the display.
    let space = PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound: None,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    // The room is the display's own, which the card's box does not shrink.
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!(room, (0, 15, 1920, 1065));

    // A 4:3 photograph at fit-to-screen fills the room's height, and the card's 400 pixels are
    // no ceiling for it.
    let content = pin_update_box(room, (4000, 3000), PreviewScale::FitToScreen);
    assert_eq!(content, (260, 15, 1660, 1065));
    assert_eq!(pin_bound_after(None, false, content), Some(1400));

    // The file after it is fitted into a square of that side, cut to the room it is on.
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

/// The box a measure answers with while it runs is a wait rather than a shape, and what makes
/// it a wait is the read running behind it: the placeholder is a square, so laying a swap out
/// at it is a square window whatever the file is (see `box_is_the_wait` and `pin_swap_awaits`).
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

    // Nothing is reading this file, so what it was measured by is its own box, whatever that
    // is — and there is nothing for a swap to wait for.
    assert!(!pin_swap_awaits(&path, wait));

    // A read is running for it, and the box in hand is what that read answered with.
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

/// The same drag on a pin whose chrome is drawn *over* its media, which is every kind this app
/// draws for itself: the window there is the media's own box, so a drag has no caption and no
/// bar to give room to — and the box it comes out with is the media's either way.
#[test]
fn a_resize_of_a_pin_whose_chrome_is_over_its_media_has_no_room_to_leave() {
    let edge = edge(false, false, true, false);

    // What the drag produces is the media box, and the same one whether or not the kind has
    // bands of its own: a window a caption taller than the picture in it is a picture the paint
    // stretches into the band, and the band being where the next drag measures the box from is
    // what made a hand that kept at it watch the picture grow a caption per gesture.
    let media = (400, 300, 800, 600);
    let plain = dragged_from(media, PinFrame::Shaped, edge, 200, 0);
    let over = dragged_overlay(media, PinFrame::Shaped, edge, 200, 0, true);
    assert_eq!(plain, (400, 225, 1000, 675));
    assert_eq!(
        over, plain,
        "the window is the media and nothing is added to it"
    );

    // A gesture that asks for the box it already has is the sharpest way to say it: nothing
    // about the box may move, however many times it is done.
    let mut box_ = over;
    for _ in 0..8 {
        box_ = dragged_overlay(box_, PinFrame::Shaped, edge, 0, 0, true);
    }
    assert_eq!(box_, over, "a drag of nothing changes nothing");

    // And one that asks for a bigger box leaves the media's own shape in the box it leaves.
    let grown = dragged_overlay(over, PinFrame::Shaped, edge, 200, 0, true);
    assert_eq!(grown, (400, 150, 1200, 750));
    assert_eq!(
        (grown.2 - grown.0) as f64 / (grown.3 - grown.1) as f64,
        4.0 / 3.0,
        "the media keeps its shape"
    );
}

/// A window is pulled smaller by the same drags that pull it larger, from every edge and every
/// corner: an inward pull is a box under the hand, and a box that only ever grew was a resize
/// with half of its range missing.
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

/// A box a drag carried past the top border is resized from its top edge without collapsing:
/// the top edge may keep growing up past the border while the bottom stays where the drag left
/// it, and pulling it down shrinks the same way.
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

/// A resize begun from a box a drag left partly off the room keeps the dragged place where
/// the hand did not change the size: a maximized window fills the room in one dimension, so
/// asking past the room is refused and the size comes back unchanged — and centering an
/// unchanged room-sized box would snap it back onto the room's edge, forgetting the drag.
/// That is Maximize → drag → resize jumping back to the top; a drag → resize while not
/// maximized never fills the room, so it never meets the clamp at all.
#[test]
fn a_resize_from_a_dragged_maximized_box_keeps_the_dragged_place() {
    // A maximized 4:3 picture fills the 1200x900 room exactly, then is carried to
    // (100, 90): partly off the room's right and bottom edges.
    let moved = (100, 90, 1300, 990);

    // Pulling the left edge further out cannot grow past the room, so the box is
    // already what the hand asked for: the top stays at the dragged line 90
    // rather than snapping back to the room's top 0.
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
    // The user's own gesture: pulling the top border up cannot grow past the
    // room either, so the left stays at the dragged line 100.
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

/// The same promise for a kind laid out to its box: a maximized page fills the room in
/// both dimensions, so a refused grow on one axis must not re-center the other back
/// onto the room either.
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

/// Maximize → drag → resize keeps the place the drag left the window at, whichever edge
/// is pulled. This is the whole of the snapping: a maximized window fills the room, so on the
/// axis the hand is not on there is no room left for the box to be centred in, and the clamp
/// that keeps it inside the room collapses onto the room's edge instead — a top-edge drag
/// taking a 16:9 picture from left 100 to 33, and a left-edge drag taking it from top 90 to
/// 19, which is the window jumping to the top of the screen the moment an edge is touched.
///
/// Note that the picture's own shape is kept on both axes, so the size on the *untouched* axis
/// changes too: a guard that only kept the place when the size had not moved never sees this
/// case, which is why the snapping survived it.
#[test]
fn a_resize_of_a_maximized_box_keeps_the_dragged_place_on_both_axes() {
    // A maximized picture filling the 1200x900 room, then carried to (100, 90).
    let moved = (100, 90, 1300, 990);

    // Every edge and corner, for a picture that keeps its shape as it grows.
    let cases: [(&str, PinResize, i32, i32); 5] = [
        ("top", edge(false, true, false, false), 0, 25),
        ("bottom", edge(false, false, false, true), 0, 25),
        ("left", edge(true, false, false, false), 25, 0),
        ("right", edge(false, false, true, false), 25, 0),
        ("bottom-right", edge(false, false, true, true), 25, 25),
    ];
    for (name, e, dx, dy) in cases {
        let got = dragged_overlay(moved, PinFrame::Shaped, e, dx, dy, true);
        // Only the line under the hand may move: an axis the hand is not on has to stay where
        // the drag left it, which is the whole of what the snapping broke.
        if !(e.left || e.right) {
            assert_eq!(got.0, moved.0, "the left line moves on a {name} drag");
        }
        if !(e.top || e.bottom) {
            assert_eq!(got.1, moved.1, "the top line moves on a {name} drag");
        }
    }

    // And for a page laid out to its box, which resizes one dimension at a time — the
    // same promise, asked of the axis the page's resize does not touch.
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

/// A drag cannot take the media off the display it is on, and the shape it keeps is kept
/// against that limit rather than cut by the placement afterwards: a box pulled wider than the
/// room has, whose other side was then trimmed to bring it back, is a picture of another shape
/// inside the box drawn around it.
#[test]
fn a_drag_is_stopped_by_the_room_rather_than_cut_by_it() {
    // A box against the top of the room has nowhere to grow upwards, so the line it is centered
    // on is a line it is moved along rather than held to: a right-edge pull still grows it.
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

    // The same for a corner: the box may not be pulled past the room's own edge.
    let content = dragged_from(
        (400, 300, 800, 600),
        PinFrame::Shaped,
        edge(false, false, true, true),
        10_000,
        10_000,
    );
    assert_eq!(content, (400, 300, 1200, 900));
}

/// The four places a window can be resized from are found where they are drawn, and the middle
/// of it is not one of them: a band is a band, and a pointer that is not on one is a pointer
/// with nothing of the frame under it.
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

    // A side, at the middle of it, on all four sides.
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

    // A corner, on all four of them — the top two included, which are the two a caption asked
    // about first would have swallowed.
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

    // A corner's band is wider than a side's, so a point just inside one is the corner.
    assert_eq!(
        pin.resize_edge(10, 10),
        Some(edge(true, true, false, false)),
        "inside the corner's band"
    );

    // And the media, the caption off to one side of it, and every point outside the bands are
    // none of the eight.
    assert_eq!(pin.resize_edge(width / 2, height / 2), None);
    assert_eq!(pin.resize_edge(40, 40), None);
    assert_eq!(pin.resize_edge(40, height / 2), None);
    assert_eq!(pin.resize_edge(width / 2, 40), None);

    // And a point outside the window is on none of them, however far past an edge it sits: every
    // outside point is past at least one side's band by arithmetic alone, so answering one as an
    // edge is how a press on a menu panel outside the card came to resize it instead (see
    // `pin_resize_edge`).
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

/// A press that lands on the window the engine draws a document in begins what a press on the
/// same place of any other kind's band begins: a resize on an edge of the pin's own window —
/// the edges that window covers, which is every one of them but the caption's — and a move
/// anywhere else. The point is read from the pointer rather than from a message, so it arrives
/// in screen coordinates and the window's own origin is taken out here.
#[test]
fn a_press_on_the_engines_window_begins_the_drag_its_place_means() {
    // A pin whose window is (100, 100, 700, 500): the caption is the strip along the top, and
    // the engine's window is everything below it and the full width.
    let window = (100, 100, 700, 500);
    let action_at =
        |x: i32, y: i32| pinned_engine_press_action(window, 96, PinFrame::Shaped, (x, y));
    let edge_of = |action: PinDragAction| match action {
        PinDragAction::Resize(edge) => Some(edge),
        PinDragAction::Move | PinDragAction::Pan { .. } => None,
    };

    // The middle of the band is the media, which is the handle a window's body is.
    assert!(matches!(action_at(400, 300), PinDragAction::Move));

    // The left, right and bottom edges of the pin's window are the engine's window's own —
    // the caption is above them — so a press there is a resize, in the same bands the window
    // procedure finds them in.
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

    // And a point off the window is the media's handle rather than an edge's band: the edges are
    // inside the box, so a press past one carries the window rather than resizing it.
    assert!(matches!(action_at(700, 300), PinDragAction::Move));
    assert!(matches!(action_at(400, 500), PinDragAction::Move));

    // A hand just inside the edge is the media, which is the same border a press on the
    // opaque parts of the pin is measured by — eight pixels at this scale.
    assert!(matches!(action_at(109, 300), PinDragAction::Move));
    assert!(matches!(action_at(400, 490), PinDragAction::Move));

    // A window that offers no resize at all — a sound's card — moves from its edges as it
    // does from its middle: the edges are not the pin's to offer there.
    let card = |x: i32, y: i32| pinned_engine_press_action(window, 96, PinFrame::None, (x, y));
    assert!(matches!(card(100, 300), PinDragAction::Move));
    assert!(matches!(card(400, 300), PinDragAction::Move));
}

/// A hand on the left border and a hand on the right border each take the edge it holds where the
/// hand put it, on the road a real press begins, and neither ever moves the edge it is not holding.
///
/// **The stroke is the one `begin_pin_drag` records and `apply_pin_drag` applies**: the box the
/// window stood at, the place the pointer was, the edge under the hand, and where the pointer is
/// now. Only the two things a test cannot have are stood in — a pin window whose box the machine
/// would report, and a pointer that has moved — and the box that comes out is read off the pin,
/// which is the box the window is placed at.
///
/// **The left border is the one an anchor can be wrong about.** Its box is built from the right
/// edge (`left = content.2 - width`), so a width the room, the shape or the smallest box a hand can
/// take hold of cuts short is a left edge that is not where the hand is — while a right-edge stroke
/// keeps `content.0` and could not show it at all. So both are asked, at the same delta and at the
/// two clamps, and the answer is the same one on each: the edge under the hand lands under the
/// hand, and the opposite edge has not moved. A border that comes back anywhere else is the
/// "magnet" the resized window was reported as.
#[test]
fn a_left_border_and_a_right_border_stroke_each_land_the_edge_where_the_hand_put_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // The room the app reads for a box: the work area of the display the box's middle stands on,
    // with nothing taken off it for a pin whose chrome is drawn over its media.
    let room = work_area_at(100, 100);
    let start = (
        room.left + 400,
        room.top + 300,
        room.left + 800,
        room.top + 600,
    );
    let floor = logical_px(96, PIN_MIN_MEDIA_PIXELS).max(8);

    // What the hand asks of each border, and what each border keeps: the edge under the hand moves
    // by the stroke, and the opposite edge stays exactly where it was. The last one is a clamp with
    // a nameable number in it — the room's own edge, which is where a box can be pulled out to and
    // no further.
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
        // **Where the edge is asked to land is the travel the stroke was applied by**, read back
        // off the drag, rather than the number the test asked for: the pointer these strokes are
        // measured from is the machine's own, and a hand on it while the suite runs moves the point
        // the pass reads a moment after the test read it (see `a_border_stroke`). What is asserted
        // is unchanged — the edge under the hand lands where the hand put it, and only that edge
        // moves — and the clamp is a number of its own, because a room's edge is not a travel.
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

    // The other clamp, which has no number worth writing down: the smallest box a hand can take
    // hold of is the shape's — a 4:3 box may not be smaller than a certain *height*, and its width
    // follows from that — so what is asserted is the anchor and the stop, not the arithmetic.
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

    // And the two borders of the same delta leave the same box, mirrored: neither is answered by
    // arithmetic of its own.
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

/// A stroke that pulls a pin's edge back *in* leaves the picture filling the box the stroke came
/// out with, and not the larger one the step before it had: a picture still drawn at the larger
/// box is a picture with room around it, and the press that follows carries the picture rather
/// than the window — a pin that cannot be moved by hand at all until something lays it out again
/// (see `begin_pin_pan`).
#[test]
fn a_stroke_that_pulls_an_edge_in_leaves_a_press_carrying_the_window_rather_than_the_picture() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // A picture the wheel zooms, taken up filling the box it stands at: the state every pin of
    // the kind starts in, and the state a resize owes it back to.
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

    // The right border taken hold of and pulled 100 pixels in, so that the box the stroke leaves
    // is smaller than the one the step before it was drawn at.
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

/// A pin on a film at a box, with the live bar and the shape a video is taken up with.
fn stand_a_pin_at(content: ScreenRegion) {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("a-border-stroke.mkv");
    pin.transport_bar = true;
    pin.transport_live = true;
    pin.transport.begun(30.0, true, false);
    stand_pin(Some(pin));
}

/// The box a border stroke leaves, on the road the press began, and the travel it was applied by:
/// the drag a hand would have recorded, measured from where the pointer is now back to where the
/// stroke began, and the pointer's own travel as the pass that applied it read it.
///
/// **The travel is answered rather than assumed to be the number asked for.** The pointer is the
/// machine's, and this is the one number here that moves on its own: a hand on the mouse while the
/// suite runs moves the point between the test's look at it and the pass's, and a stroke asserted
/// against the test's own look is a pixel out through no fault of the box. Asked of the drag the
/// pass recorded, the same stroke is the same box however the machine's pointer was moving.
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

    // The point the pass read, which is the travel it applied the stroke by (see `apply_pin_drag`).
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

// The `Text → Render HTML` switch, stood by the page tests below (see `pin_keys`).
use super::pin_keys::RenderHtml;

/// The specimen's share of the display, stood where a test asks and put back when the guard is
/// dropped (the house pattern: `RenderHtml`).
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

/// A file the browser engine draws is laid out at the box its own preview takes rather than at the
/// pin's whole room: the shape the file measures at, fitted to the work area at the share a take-up
/// names for its kind, in the middle of the box the pin occupies now. It is the box a fresh pin of
/// the same file stands in, which is the whole of what a swap is asked to give it (see
/// `pinned_media_box` and `effective_preview_scale`).
///
/// The old answer was the pin's room for all three of these, because all three are kinds
/// `media_dimensions` answers for itself: a drawing laid out in a box nothing asked it for, and a
/// page the engine then drew into a window far larger than the page box it was measured at.
#[test]
fn an_engine_drawn_file_is_given_the_box_its_own_preview_takes() {
    let _room = the_room_to_itself();

    // A machine with no runtime draws none of these, and the box a drawn file is given is the
    // whole subject here (see `webview_preview::can_draw`).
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

    // The switch is off by default, and a page the engine draws is the third of the three it has
    // to be on for.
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
        // The place is the pin's own, so a window the hand has moved keeps it: the caption above
        // the box may push a box as tall as the room down, so what this asks is which way the box
        // moved rather than where it stands (see `pin_swap_content`).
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

/// A bound the pin carries is a ceiling for the bound files after it, not a share applied again: a
/// specimen at `By Screen 50%` whose bound is its own box is left at that box rather than folded in
/// half once more (see `pin_update_box`).
///
/// That halving is what was reported: a `ttf` whose measured box was 1080 by 720 came out of a swap
/// into a pin of the same size as 540 by 360, because the share its kind names was applied on top
/// of a box that was already the share's own.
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

    // `By Screen 50%`, which is the share the reported file was under.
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

    // The pin was given this file's own box as its bound, which is every pin taken up on a file
    // that was laid out at its own size.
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

    // And the box is the middle of the box the pin occupies rather than the middle of the display:
    // a swap keeps the place a hand put the window (see `pin_swap_centre`).
    assert_eq!(
        ((laid_out.0 + laid_out.2) / 2, (laid_out.1 + laid_out.3) / 2),
        pin_swap_centre(space(Some(bound))),
        "the window moved off the place it stood rather than changing size about its middle"
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// A bound the pin carries is the side an engine-drawn file's longer side takes, whichever way it
/// goes: a file the bound is larger than is drawn *up* to it, and one the bound is smaller than is
/// drawn down — never past it, and never at its own size in the middle of it, its aspect kept (see
/// `pin_update_box` and `pinned_media_box`).
///
/// The old answer was a ceiling only: a file the bound could hold was left at its own box, so a
/// small drawing into a window the hand had dragged out stayed small.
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

    // The file's own box, one square and one taller than it is wide: `By Screen 100%` is the share
    // that leaves each of them at what it measured at, so the bound is the only thing in play.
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

/// **A press in an edge band of the window is the window's even where a panel floating over the media
/// reaches it.** The pace's panel hangs off the far end of a picture's bar and reaches toward the
/// window's right and bottom edges, so a press there taken by the panel is a window that cannot be
/// resized from two of its four sides while the slider is up (see `pinned_press_on`).
///
/// The press a panel away from every edge still takes the pace, which is the half that says the
/// panel is answered at all rather than dropped for the frame around it.
#[test]
fn a_press_in_the_frame_band_of_the_pace_panel_resizes_the_window() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // A picture at a box whose bottom edge the panel hangs over: the panel is `VOLUME_PANEL_HEIGHT`
    // tall and reaches past a window this short, which is the overlap the report is about.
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
    // The recorder stands in for the window a drag is measured against, which is the machinery a test
    // has no desktop for (see `PinWindow` and `RecordedPinWindow`).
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

    // Inside the panel, and inside the window's bottom edge band.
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

    // The drag the edge began is let go of before the pace is asked, so that what the second press
    // answers is read off the press alone.
    with_pin(|pin| pin.dragging = None);
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
            .is_none(),
        "nothing is carried before the second press"
    );

    // The same panel, away from every edge: the pace is what a press there is. The panel is taller
    // than this box, so the row used is one of its own that is inside all four bands.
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
