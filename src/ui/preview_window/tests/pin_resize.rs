use super::*;

/// **A step that grows is a step whose window has to be down before its film is**, and one that
/// shrinks is the other way round (see `apply_pin_drag`). The direction is read off the box the step
/// came from against the one it goes to, on either axis.
#[test]
fn a_resize_step_grows_where_either_side_of_it_is_pulled_out() {
    let at = (100, 100, 500, 400);

    assert!(
        a_resize_step_grows(at, (100, 100, 600, 400)),
        "a box pulled wider grew"
    );
    assert!(
        a_resize_step_grows(at, (100, 100, 500, 500)),
        "and so did one pulled taller"
    );
    assert!(
        a_resize_step_grows(at, (200, 100, 700, 400)),
        "and a box pulled wider and shorter at once, because the side it exposes is the one the \
         order is about — the two boxes cross rather than nest there, so no order keeps the film \
         inside and the side that grew is the one the order can still get right"
    );
    assert!(
        !a_resize_step_grows(at, (100, 100, 400, 300)),
        "a box smaller on both sides shrank"
    );
    assert!(
        !a_resize_step_grows(at, at),
        "and a step that changed neither side is no growth, so it takes the shrinking order: the two \
         commits then write the same box whichever goes first"
    );
}

#[test]
fn a_resize_keeps_the_shape_of_what_is_pinned() {
    // A media box 400 x 300, dragged by its right edge 200 to the right: the media grows by
    // half in both directions rather than being stretched sideways, the edge that was not
    // dragged stays where it was, and the window grows around the line it was on — which is
    // what an image viewer does with a picture it is being made wider.
    let content = dragged(edge(false, false, true, false), 200, 0);
    assert_eq!(content, (400, 225, 1000, 675));
    assert_eq!(
        (content.2 - content.0) as f64 / (content.3 - content.1) as f64,
        400.0 / 300.0,
        "the media keeps its shape"
    );

    // And the same drag from the left edge grows it away to the left, with the right edge it
    // did not drag the one that stays.
    assert_eq!(
        dragged(edge(true, false, false, false), -200, 0),
        (200, 225, 800, 675)
    );

    // A vertical edge keeps the horizontal line it was on for the same reason.
    assert_eq!(
        dragged(edge(false, false, false, true), 0, 150),
        (300, 300, 900, 750)
    );
    assert_eq!(
        dragged(edge(false, true, false, false), 0, -150),
        (300, 150, 900, 600)
    );

    // A corner asks for both sides at once, and what the shape allows is one of the two
    // answers: the nearer of them to what the hand asked for is the one the box takes.
    assert_eq!(
        dragged(edge(false, false, true, true), 200, 30),
        (400, 300, 1000, 750)
    );
    // And the corner opposite the one being dragged is the one that stays.
    assert_eq!(
        dragged(edge(true, true, false, false), 100, 75),
        (500, 375, 800, 600),
        "the bottom-right corner of the box did not move"
    );
}

/// A corner dragged against the room the media is kept inside moves the box with the hand the whole
/// way, a pixel at a time, and stops at the room's edge rather than jumping to it.
///
/// This is the shape of the bug it was written for: the two answers a shape has for a corner — one
/// worked out from the width the hand asked for, one from the height — were compared *after* each had
/// been cut to the room, so the nearer of the two could be the box at the room's edge one step and a
/// box a hundred pixels inside it the next, with the hand moving a pixel. A corner pulled along the
/// top of the screen therefore leapt back and forth between those two boxes for as long as the drag
/// lasted, which is the snapping a corner does at the edge of a display and nowhere else.
#[test]
fn a_corner_dragged_against_the_room_stops_at_its_edge_and_never_jumps_to_it() {
    // The pin of that bug, as the log of it had it: a media box 516 by 730 whose top right corner is
    // pulled up and to the right until the room's own top and right are reached, which for this
    // shape is the same box from both sides.
    let press = (1092, 323, 1608, 1053);
    let aspect = (press.2 - press.0) as f64 / (press.3 - press.1) as f64;
    let space = |content| PinSpace {
        content,
        room: ScreenBounds {
            left: 0,
            top: 0,
            right: 1836,
            bottom: 1400,
        },
        overlay: true,
        transport: false,
        caption: 0,
    };

    let mut previous = press;
    for travel in 1..=400 {
        // One pixel of hand on each edge, every step: the top going up and the right going right.
        let (dx, dy) = (travel, -travel);
        let content = resize_pinned_content(
            space(press),
            edge(false, true, true, false),
            dx,
            dy,
            96,
            PinFrame::Shaped,
        );

        assert!(
            content.0 >= 0 && content.1 >= 0 && content.2 <= 1836 && content.3 <= 1400,
            "the box {content:?} left the room the drag is kept inside"
        );
        assert!(
            ((content.2 - content.0) as f64 / (content.3 - content.1) as f64 - aspect).abs() < 0.02,
            "the box {content:?} is not the shape the media is"
        );

        let (was_width, was_height) = (previous.2 - previous.0, previous.3 - previous.1);
        let (width, height) = (content.2 - content.0, content.3 - content.1);
        assert!(
            (width - was_width).abs() <= 2 && (height - was_height).abs() <= 2,
            "a pixel of hand took the box from {previous:?} to {content:?}"
        );

        previous = content;
    }

    // And it does reach the room, which is the whole of what the drag was for.
    assert_eq!(
        (previous.1, previous.2),
        (0, 1836),
        "the corner stopped short of the room's own edge: {previous:?}"
    );
}

/// A pin shown another file keeps the box it has: what the new file is given is the largest box
/// of its own shape that the room can hold at the scale it is given, in the middle of it. So the
/// window a swap comes out of stands where the window was and is no larger than the room,
/// whatever the two files' shapes are, and what is drawn in it is the shape of the file that
/// replaces the pin's rather than the shape of the file it replaces.
#[test]
fn a_swap_fits_the_new_shape_into_the_box_the_pin_has() {
    // A media box 800 by 500, with a window around it that is nobody's business here.
    let room = (100, 200, 900, 700);

    for shape in [
        (1920u32, 1080u32),
        (1080, 1920),
        (100, 100),
        (4000, 400),
        (1, 1),
        (500, 800),
        (800, 500),
    ] {
        let content = pin_update_box(room, shape, PreviewScale::FitToScreen);
        let width = (content.2 - content.0).max(1);
        let height = (content.3 - content.1).max(1);
        let shape_ratio = shape.0 as f64 / shape.1 as f64;

        assert!(
            content.0 >= room.0
                && content.1 >= room.1
                && content.2 <= room.2
                && content.3 <= room.3,
            "a {shape:?} file was given a box outside the pin's own: {content:?}"
        );
        assert!(
            (width as f64 / height as f64 - shape_ratio).abs() < 0.02 * shape_ratio,
            "the box {content:?} does not have the shape of the file ({shape:?})"
        );
        assert!(
            (content.0 - room.0 - (room.2 - content.2)).abs() <= 1
                && (content.1 - room.1 - (room.3 - content.3)).abs() <= 1,
            "the box {content:?} is not in the middle of the pin's own"
        );
    }
}

/// The room a swap is fitted into is the bound the pin carries rather than the box the file
/// before it left, so a pin that is shown file after file keeps the size it went up with: what
/// fitting one shape into the box another came out of does is take a side off it, and a run of
/// files whose proportions disagree would walk the window down to nothing one file at a time.
///
/// And the bound is a side rather than a box, so a shape the pin was never given still gets the
/// whole of it: the tall file below is given 800 pixels of height — more than the box the pin
/// went up with had — because 800 is the side the user's own hand accepted.
#[test]
fn a_swap_is_fitted_into_the_bound_rather_than_the_box_the_last_file_left() {
    // A pin that went up at 800 by 500, whose longest side is now what every file may use, and
    // the box it stands in now: a swap may take the window down from the bound and never past
    // it.
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let bound = 800;
    let mut current = (100, 200, 900, 700);
    let centre = ((current.0 + current.2) / 2, (current.1 + current.3) / 2);

    // The shapes a listing holds, and the one setting that fills the bound whatever the file's
    // own pixels are — the scale that shrinks fastest when the room is the last file's box.
    let shapes = [(1920u32, 1080u32), (1080, 1920), (4000, 400), (100, 100)];

    // Twice round the same files: what the pin is given for one is the same answer in both
    // passes, which is the whole of what the old box being the room had taken away.
    let mut passes: Vec<Vec<(i32, i32)>> = Vec::new();
    for _ in 0..2 {
        let mut sizes = Vec::new();

        for shape in shapes {
            let space = PinSwapSpace {
                current,
                bound: Some(bound),
                transport_bar: false,
                overlay: true,
                caption: pinned_caption_height(96, None),
                maximized: false,
                room: bounds,
            };
            current = pin_update_box(
                pin_swap_room(space, bounds, 96),
                shape,
                PreviewScale::FitToScreen,
            );

            let (width, height) = (current.2 - current.0, current.3 - current.1);
            let middle = ((current.0 + current.2) / 2, (current.1 + current.3) / 2);
            assert!(
                width <= bound && height <= bound,
                "a {shape:?} file was given a box larger than the bound: {current:?}"
            );
            assert!(
                (middle.0 - centre.0).abs() <= 1 && (middle.1 - centre.1).abs() <= 1,
                "the box {current:?} has moved from where the window stands"
            );

            sizes.push((width, height));
        }

        passes.push(sizes);
    }

    assert_eq!(
        passes[0], passes[1],
        "a file was given a different box the second time it was shown"
    );
}

/// A maximized pin walks its files against the display's room, and not against the box the
/// file before each one left.
///
/// This is the same rule the bound keeps above, in the one place it was not kept: a
/// maximized window is the one that fills its display, so every file it walks to is fitted
/// to the room afresh. Measured against the last file's box instead, each step is fitted
/// into a box the step before shrank — 16:9 into 16:9, then 4:3 into that, then 1:1 into
/// that — so a window walked far enough shrinks to the smallest shape in the folder and
/// keeps shrinking, while the caption goes on drawing the restore glyph the whole way,
/// because the maximize is a state about the room and was never given up.
#[test]
fn a_maximized_pin_walks_its_files_against_the_room_and_not_the_last_box() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-maximized");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };

    // The room a maximized window's media is laid out in: the display's own, less the
    // caption above it (see `pinned_room`).
    let room = pinned_room(bounds, 96, false, false, pinned_caption_height(96, None));

    // Five files of real shapes, walked in an order that makes the ratchet visible: a wide
    // one, a tall one, a square, a strip, and the wide one again. What a user hammering
    // next through a mixed folder actually does.
    let shapes = [
        (1920u32, 1080u32),
        (1080, 1920),
        (1000, 1000),
        (4000, 400),
        (1920, 1080),
    ];

    // A file per shape, each a real picture of that size, so that the measure is an answer
    // and the swap a laying out rather than a wait (see `pin_swap_awaits`).
    let files: Vec<PathBuf> = shapes
        .iter()
        .map(|(width, height)| {
            let path = folder.join(format!("{width}x{height}.png"));
            image::save_buffer(
                &path,
                &vec![0x40u8; (*width * *height * 3) as usize],
                *width,
                *height,
                image::ExtendedColorType::Rgb8,
            )
            .expect("a written picture");
            // The picture's own box, held where the measure would leave it: what a swap lays
            // out is the answer to a measure read off the preview thread, and a test has no
            // thread to wait for (see `picture_box`).
            hold_box(
                &path,
                &file_version(&path),
                &MeasureScope::File,
                Some((*width, *height)),
            );
            path
        })
        .collect();

    // Walk the folder, carrying the box each file was laid out in as the box the next one
    // is swapped into. That carrying is the whole of the bug, and it is why the walk has to
    // be continuous rather than restarted: a maximized swap that measures the new file
    // against the box the last one left makes every step a smaller step, so the window
    // shrinks a little on every keypress and never comes back. A walk restarted from the
    // room each time would ratchet identically on every lap and look perfectly stable,
    // which is why the box is carried through rather than reset.
    //
    // Three laps is enough to see it, and not so many that the test is slow: each step is
    // one fit of one shape.
    let mut current = room_bounds_as_region(room);
    let mut laps: Vec<Vec<(i32, i32)>> = Vec::new();

    for _ in 0..3 {
        let mut sizes = Vec::new();

        for path in &files {
            let space = PinSwapSpace {
                current,
                bound: None,
                transport_bar: false,
                overlay: false,
                caption: pinned_caption_height(96, None),
                maximized: true,
                // The room the production reader builds, caption and all, and not the bare
                // display: a test that laid its files out against a room nothing lays out
                // against is a test of its own fixture.
                room: pinned_room(bounds, 96, false, false, pinned_caption_height(96, None)),
            };
            let Some(PinBox::Measured(laid_out)) =
                pin_update_content(space, path, bounds, 96, TEST_SCREEN_HEIGHT)
            else {
                panic!("a measured picture was not laid out");
            };

            current = laid_out;
            sizes.push((current.2 - current.0, current.3 - current.1));
        }

        laps.push(sizes);
    }

    // Every lap of the same five files is the same as every other. A window measured
    // against the last file's box cannot be: each lap comes back smaller than the one
    // before, which is the window shrinking away under a caption still drawing the restore
    // glyph — because nothing ever gave the maximize up, so nothing said it had stopped
    // being one.
    assert_eq!(
        laps[0], laps[1],
        "a maximized window was given a different box the second time a file was shown"
    );
    assert_eq!(
        laps[1], laps[2],
        "a maximized window kept shrinking over a third lap of the same files"
    );

    // And a file that fills the room still fills it, so "maximized" is a window of the
    // room's size and not a name for no larger a box than before.
    //
    // The room is 1920 by 1050 — the display's own 1080 less the caption. A 16:9 file
    // fitted to it fills the height and is 1867 wide, since 16:9 of 1050 is 1866.67: the
    // picture's own shape at the room's own height, which is the largest this display has
    // to give it. Under the ratchet the same file came back 105 by 59.
    assert_eq!(
        laps[0][0],
        (1867, 1050),
        "a maximized pin's own 16:9 file no longer fills the room"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A maximized window walks onto a file smaller than the room, and the file
/// is drawn as large as the display can show it.
///
/// The maximize itself fits the file to the room — up as well as down (see
/// `pinned_media_box`) — and the walk a maximized window takes is laid out by
/// the same rule, because the maximize is a state about the room and never
/// stopped being one. A swap that kept the percentage the hover scale names
/// instead would draw a small file at its own size while the caption went on
/// drawing the restore glyph: the button would say maximized and the preview
/// would not be, which is the one thing a maximize is not.
#[test]
fn a_maximized_pin_fits_a_file_smaller_than_the_room_to_the_room() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-maximized-small");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };

    // The room a maximized window's media is laid out in: the display's own,
    // less the caption above it (see `pinned_room`).
    let room = pinned_room(bounds, 96, false, false, pinned_caption_height(96, None));

    // A picture smaller than the room in both directions — the one shape a
    // percentage of its own size and a fit to the room disagree about, and so
    // the one a wrong scale is shown by.
    let path = folder.join("400x300.png");
    image::save_buffer(
        &path,
        &vec![0x40u8; (400 * 300 * 3) as usize],
        400,
        300,
        image::ExtendedColorType::Rgb8,
    )
    .expect("a written picture");

    // And the box the picture is measured at, held where the measure would leave it (see
    // `picture_box`).
    hold_box(
        &path,
        &file_version(&path),
        &MeasureScope::File,
        Some((400, 300)),
    );

    let space = PinSwapSpace {
        current: room_bounds_as_region(room),
        bound: None,
        transport_bar: false,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: true,
        room,
    };

    let Some(PinBox::Measured(laid_out)) =
        pin_update_content(space, &path, bounds, 96, TEST_SCREEN_HEIGHT)
    else {
        panic!("a measured picture was not laid out");
    };

    // The room is 1920 by 1050. A 4:3 picture fitted to it is height-bound —
    // 1050 of height, and 4:3 of that is 1400 of width — which is the box the
    // maximize the window is in gives it, and not the 400 by 300 a percentage
    // of its own size would.
    assert_eq!(
        (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1),
        (1400, 1050),
        "a maximized window's small file is fitted to the room, up as well as down"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A double-click that asks for the window's size back is the whole of what a fresh take-up of the
/// file would have been given: the file measured as its kind is measured, fitted into the room the
/// pin's own chrome leaves at the share the scaling setting names for that kind, and put in the
/// middle of that room — the size a hand pulled the window to replaced by this box as the bound the
/// files after it are fitted into, and a maximize given up with it.
///
/// The size comes from the *setting* rather than from the box the window is standing in, and both
/// ways it can be wrong are asked of: a window pulled down to 200 by 150 comes back 400 by 300 at
/// the picture's own `100%`, and one pulled out to 800 by 600 comes back down to 200 by 150 at
/// `50%`.
#[test]
fn a_window_the_hand_sized_is_put_back_to_the_size_the_setting_asks_for() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-reset-size");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join("400x300.png");
    image::save_buffer(
        &path,
        &vec![0x40u8; (400 * 300 * 3) as usize],
        400,
        300,
        image::ExtendedColorType::Rgb8,
    )
    .expect("a written picture");

    // And the picture's own box, held where the measure read off the preview thread would leave
    // it (see `picture_box`).
    hold_box(
        &path,
        &file_version(&path),
        &MeasureScope::File,
        Some((400, 300)),
    );

    // A pin showing that picture, with its window pulled by hand to a size of its own: a box in the
    // corner of the screen it stands on, the bound such a drag leaves behind written down with it
    // (see `overlay_pin`), and a maximize standing that the reset has to give up.
    let room = work_area_at(0, 0);
    let pulled_small = (room.left, room.top, room.left + 200, room.top + 150);
    let pulled_wide = (room.left, room.top, room.left + 800, room.top + 600);

    // The media behind the window, so that the tick this asks is a tick with a pin still standing:
    // a pin whose media reads as gone is taken down rather than given a box (see
    // `pin_media_is_alive`).
    let mut media = create_loading_media(400, 300);
    media.media_type = MediaType::StaticImage;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // One reset through the loop's own drain, which is where a double-click's own reset is answered:
    // the pair itself is what asks for it, and a press is a procedure this test has no window for
    // (see `press_carries_the_pin`).
    let reset = || {
        let mut request = None;
        let mut wait = None;
        let mut started = None;
        let mut offset = 0.0;
        let mut paused = None;
        ask_pin(PinCommand::ResetSize);
        unsafe {
            pin_command_request(
                HWND(0x1000 as *mut _),
                &mut request,
                &mut wait,
                &mut started,
                &mut offset,
                &mut paused,
                false,
                None,
            );
        }
        request
    };

    for (setting, content, size) in [
        (PreviewScale::Percent(100), pulled_small, (400, 300)),
        (PreviewScale::Percent(50), pulled_wide, (200, 150)),
    ] {
        let _picture_scale = PictureScale::stood_at(setting);

        let mut pin = overlay_pin(content, PinChrome::always());
        pin.path = path.clone();
        pin.restore = Some((0, 0, 800, 600));
        stand_pin(Some(pin));

        let Some(PreviewMessage::PinBox(reset_box)) = reset() else {
            panic!("a reset at {setting:?} asked for no box");
        };

        assert_eq!(
            (reset_box.2 - reset_box.0, reset_box.3 - reset_box.1),
            size,
            "the window is not the size a picture of 400 by 300 is given at {setting:?}"
        );

        // The room the pin leaves its media is the screen's own work area, this pin's chrome being
        // drawn over its media: what the box is put in the middle of is asked as the rule rather
        // than as a number, the display being the machine's own.
        let (left, right) = (reset_box.0 - room.left, room.right - reset_box.2);
        assert!(
            (left - right).abs() <= 1,
            "the window is not in the middle of the room it stands on: {reset_box:?} in {room:?}"
        );

        let (bound, restore, written) = pin_state()
            .and_then(|pinned| {
                let pin = pinned.pin()?;
                Some((pin.bound, pin.restore, pin.content))
            })
            .expect("the pin this test stood");
        assert_eq!(
            written, reset_box,
            "the box asked for is not the box the pin was written with"
        );
        assert_eq!(
            bound,
            Some(
                (reset_box.2 - reset_box.0)
                    .max(reset_box.3 - reset_box.1)
                    .max(1)
            ),
            "the box the reset landed in is not the bound the files after it are fitted into"
        );
        assert_eq!(
            restore, None,
            "a reset left the maximize it found standing, so the caption goes on drawing a restore"
        );
    }

    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// A reset's box is a box chosen for the whole of the window, so it is the bound the files picked
/// in afterwards are fitted into, as a pulled edge's box and a maximize's are: the size a hand pulled
/// the window to is replaced by the reset box rather than left standing (see `reset_pinned_size`).
#[test]
fn a_reset_box_is_the_bound_the_files_after_it_are_fitted_into() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // The media behind the window, so that the tick this asks is a tick with a pin still standing: a
    // pin whose media reads as gone is taken down rather than given a box (see `pin_media_is_alive`).
    let mut media = create_loading_media(200, 150);
    media.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // A pin a hand pulled to a size of its own, with a bound of another size standing and a maximize
    // that the reset gives up along with it: the box the reset lands in is asked to replace both. The
    // kind is one with no size to be measured, so the box the reset keeps is this test's own
    // arithmetic rather than a decode's (see `reset_pinned_size`).
    let room = work_area_at(0, 0);
    let pulled = (room.left, room.top, room.left + 200, room.top + 150);
    let mut pin = overlay_pin(pulled, PinChrome::always());
    pin.frame = PinFrame::None;
    pin.bound = Some(800);
    pin.restore = Some((0, 0, 800, 600));
    stand_pin(Some(pin));

    let mut request = None;
    let mut wait = None;
    let mut started = None;
    let mut offset = 0.0;
    let mut paused = None;
    ask_pin(PinCommand::ResetSize);
    unsafe {
        pin_command_request(
            HWND(0x1000 as *mut _),
            &mut request,
            &mut wait,
            &mut started,
            &mut offset,
            &mut paused,
            false,
            None,
        );
    }
    assert!(
        matches!(request, Some(PreviewMessage::PinBox(_))),
        "a reset asks for the box it gave the window"
    );

    let (space, dpi) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| (pin_swap_space(pin), pin.dpi)))
        .expect("a pin up");
    let bound = space.bound.expect("a reset pin has a bound");
    assert_eq!(
        bound,
        (space.current.2 - space.current.0)
            .max(space.current.3 - space.current.1)
            .max(1),
        "the reset box is the ceiling the files after it are fitted into"
    );

    // And a file picked into the pin fills that square: its longer side is the bound.
    let bounds = work_area_at(space.current.0, space.current.1);
    let swapped = pin_update_box(
        pin_swap_room(space, bounds, dpi),
        (1280, 720),
        PreviewScale::FitToScreen,
    );
    assert_eq!(
        (swapped.2 - swapped.0).max(swapped.3 - swapped.1),
        bound,
        "an engine-drawn file picked in after the reset fills it"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// A sound's card is the one kind a pair hands no size back to: a card is framed by nothing — no
/// hand can pull one to another size — so the size it has is the size its setting asked for, and
/// what a double-click owes it is the middle. The measure goes with it, so a card is never measured
/// again at a scale the pin was not taken up at (see `reset_pinned_size`).
#[test]
fn a_card_is_given_the_middle_and_keeps_the_size_it_is_drawn_at() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // A card at a size of its own, in the corner of the screen it stands on, showing a sound no
    // machine has ever seen: a measure taken for this file would be a wait rather than a size, and
    // the whole of what is asked here is that none is taken at all.
    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 320, room.top + 96);
    let mut pin = PinnedPreview {
        frame: PinFrame::None,
        overlay: false,
        content,
        caption: 0,
        bound: None,
        ..PinnedPreview::for_test()
    };
    pin.path = std::env::temp_dir().join("a-card-no-machine-has.flac");
    stand_pin(Some(pin));

    let mut media = create_loading_media(320, 96);
    media.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    let mut request = None;
    let mut wait = None;
    let mut started = None;
    let mut offset = 0.0;
    let mut paused = None;
    ask_pin(PinCommand::ResetSize);
    unsafe {
        pin_command_request(
            HWND(0x1000 as *mut _),
            &mut request,
            &mut wait,
            &mut started,
            &mut offset,
            &mut paused,
            false,
            None,
        );
    }

    let Some(PreviewMessage::PinBox(reset_box)) = request else {
        panic!("a reset of a card asked for no box");
    };
    assert_eq!(
        (reset_box.2 - reset_box.0, reset_box.3 - reset_box.1),
        (320, 96),
        "a card was given a size of its own rather than the one it is drawn at"
    );

    let (left, right) = (reset_box.0 - room.left, room.right - reset_box.2);
    assert!(
        (left - right).abs() <= 1,
        "a card was not put in the middle of the room it stands on: {reset_box:?} in {room:?}"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

fn room_bounds_as_region(room: ScreenBounds) -> ScreenRegion {
    (room.left, room.top, room.right, room.bottom)
}

/// A pair puts the *window* in the middle of the display rather than the card alone: with the band up
/// the room the card is fitted into gives up the band's rows, so the card sits that half-row higher
/// and the band under it lands on the display the way the card alone used to (see
/// `reset_pinned_size`).
#[test]
fn a_pair_counts_the_band_under_a_card_when_it_puts_the_window_in_the_middle() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 320, room.top + 96);
    let mut pin = sound_pin();
    pin.content = content;
    // A card carries no caption above it and no transport below it, so the window it stands in is the
    // card and the band under it and nothing else (see `pin_shows_an_audio_card`).
    pin.caption = 0;
    pin.path = std::env::temp_dir().join("a-card-with-a-band-under.flac");
    stand_pin(Some(pin));

    let mut media = create_loading_media(320, 96);
    media.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // The band up over the card, at the height a band opens at, and so a window taller than the card.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    let band = pin_state()
        .and_then(|pinned| pinned.pin().map(pin_playlist::playlist_rows))
        .expect("a pin up");
    assert!(
        band > 0,
        "a band opened over a sound's card takes rows of its own"
    );

    let mut request = None;
    let mut wait = None;
    let mut started = None;
    let mut offset = 0.0;
    let mut paused = None;
    ask_pin(PinCommand::ResetSize);
    unsafe {
        pin_command_request(
            HWND(0x1000 as *mut _),
            &mut request,
            &mut wait,
            &mut started,
            &mut offset,
            &mut paused,
            false,
            None,
        );
    }

    let Some(PreviewMessage::PinBox(reset_box)) = request else {
        panic!("a reset of a card asked for no box");
    };
    assert_eq!(
        (reset_box.2 - reset_box.0, reset_box.3 - reset_box.1),
        (320, 96),
        "a card keeps the size it is drawn at"
    );

    // What the pair puts in the middle is the window, which is the card with the band under it.
    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    assert_eq!(
        window.3 - window.1,
        96 + band,
        "the window the card stands in is the card and its band"
    );
    let (above, below) = (window.1 - room.top, room.bottom - window.3);
    assert!(
        (above - below).abs() <= 1,
        "the window the card and its band make is not in the middle of the room: \
         {above} rows above it against {below} under it, {window:?} in {room:?}"
    );

    // And the band down for the tests beside this one.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// The maximize button is a toggle, and both of its presses change the pin.
///
/// A window with no restore put aside is maximized to the room and remembers the box it had;
/// a window with one is put back to it and gives it up. Which of the two it is has to be
/// read from the restore that came *in* — the two answers are never the same value, so a
/// button that checks its answer against the state it is writing silently does nothing at
/// all, in both directions, forever. That is what a check written against the outgoing
/// value does, and it is invisible from the tests below unless the decision itself is
/// asked directly.
#[test]
fn a_maximize_button_answers_in_both_directions() {
    let room = ScreenBounds {
        left: 0,
        top: 30,
        right: 1920,
        bottom: 1080,
    };
    let standing_in = (700, 400, 1700, 1000);
    let wide = (1920u32, 1080u32);

    // The first press: nothing is maximized, so the file is fitted to the room and the box
    // it stood in is put aside for the way back.
    let (maximized, remembered) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: standing_in,
        restore: None,
        shape: Some(wide),
        room,
    });

    assert_eq!(
        remembered,
        Some(standing_in),
        "a maximize did not put the box it replaced aside"
    );
    let (width, height) = (maximized.2 - maximized.0, maximized.3 - maximized.1);
    assert_eq!(
        (width, height),
        (1867, 1050),
        "a maximize is not the file fitted to the room"
    );

    // The second press, on the state the first left: the box comes back and the maximize is
    // given up, so a third press maximizes again rather than restoring a second time.
    let (restored, given_up) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: maximized,
        restore: remembered,
        shape: Some(wide),
        room,
    });

    assert_eq!(given_up, None, "a restore left a maximize behind");

    // The whole of the button in one property: what a press decides is never the state it
    // was handed. A maximize remembers a box and a restore gives it up, so the two can
    // never agree — which is what makes it safe to guard the write on the state that was
    // read, and unsafe to guard it on the value being written, since that could never
    // match. A button that did the latter does nothing at all, in both directions, and
    // nothing else about the pin would say so.
    for (restore_in, restore_out) in [(None, remembered), (remembered, given_up)] {
        assert_ne!(
            restore_in, restore_out,
            "a press of the maximize button left the pin exactly as it found it"
        );
    }

    // The box that comes back is the box that file wants rather than the one the maximize
    // filled the room with — a window put back into the maximized box would be a 16:9
    // picture in a 1867-wide box it can never grow out of, which is the stretch the button
    // was fixed for. And it is the same box every time, so a restore is not a reshuffle.
    let (restored_again, _) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: restored,
        restore: Some(standing_in),
        shape: Some(wide),
        room,
    });
    assert_eq!(
        restored_again, restored,
        "a restore of the same file gave it two different boxes"
    );
    assert_ne!(
        restored, maximized,
        "a restore is the maximized box, which is the stretch the button was fixed for"
    );
    let (width, height) = (restored.2 - restored.0, restored.3 - restored.1);
    assert!(
        width <= standing_in.2 - standing_in.0 && height <= standing_in.3 - standing_in.1,
        "a restore grew the window past the box the user had: {restored:?}"
    );

    // And the state the first press wrote is what the second one reads: a toggle that took
    // its answer from anywhere else would get this wrong.
    let (again, _) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: restored,
        restore: given_up,
        shape: Some(wide),
        room,
    });
    assert_eq!(again, maximized, "the button is not a toggle");

    // A kind laid out to whatever box it is given has no shape to fit, and the room is the
    // whole of what maximizing means for it.
    let (free, remembered) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Free,
        content: standing_in,
        restore: None,
        shape: Some(wide),
        room,
    });
    assert_eq!(
        (free.2 - free.0, free.3 - free.1),
        (1920, 1050),
        "a page of text is not maximized to the room"
    );
    assert_eq!(remembered, Some(standing_in));
}

/// A restore down gives the file on screen a box of *its own* shape, at the size the user
/// had the window at.
///
/// The box put aside belongs to whatever was on screen when the maximize was pressed. A
/// window that has since walked along the pin to a file of another shape and then restores
/// down is put into a box sized and shaped for the old file — which is a stretched window,
/// and a walk through shapes is the surest way to arrive at one. The size stays the user's,
/// because a restore undoes a maximize and does not resize; only the shape is the file's.
#[test]
fn a_restore_down_gives_the_file_on_screen_a_box_of_its_own_shape() {
    let room = ScreenBounds {
        left: 0,
        top: 30,
        right: 1920,
        bottom: 1080,
    };

    // The box a 16:9 window was left at before it was maximized, and the file that was in
    // it: its own shape, fitted to that box, which is where it was before the maximize and
    // is where a restore puts it back.
    let chosen = (700, 400, 1700, 1000);
    let before = (1920u32, 1080u32);

    // The file the walk has since landed on. Its shape is nothing like the box's, and the
    // aspect of what comes back has to follow the file rather than the box.
    let after = (1080u32, 1920u32);

    // A restore of the file the box belongs to is that box again, to the pixel: a restore
    // undoes a maximize and does not resize, so the box the user had is the answer.
    let fitted_before = pin_restored_box(before, chosen, room);
    assert_eq!(
        pin_restored_box(before, fitted_before, room),
        fitted_before,
        "a restore of the file a box was fitted to moved it"
    );

    let restored = pin_restored_box(after, chosen, room);
    let (width, height) = (restored.2 - restored.0, restored.3 - restored.1);

    // The aspect is the file's, which is the whole of what a stretched window is not. Had
    // the box been put back as it stood, this would be 1000 by 600 — a 1.67 ratio for a
    // 0.56 file, drawn 3× too wide.
    assert_eq!(
        (width as f32 / height as f32).round(),
        (after.0 as f32 / after.1 as f32).round(),
        "a tall file was restored into a wide box and would be drawn stretched"
    );

    // And the box is never larger than the one the user chose: the file is fitted into
    // their size rather than replacing it, so a restore takes nothing away.
    assert!(
        width <= chosen.2 - chosen.0 && height <= chosen.3 - chosen.1,
        "a restore grew the window past the size the user had: {restored:?}"
    );

    // A file whose shape *is* the box's shape comes back at that size, in the middle of the
    // room, which is what makes the rule above a fit and not a guess at a smaller box.
    let square = (600u32, 600u32);
    assert_eq!(
        pin_restored_box(square, (0, 0, 600, 600), room),
        (660, 255, 1260, 855),
        "a square file in a square box comes back at that size"
    );
}

/// A pin taken up as a portrait leaves the whole of its longest side for the files that follow
/// it: the widescreen file below is given 2000 pixels of width, where the box the pin went up in
/// would have given it 1000 and shown it at a third of the size (see `PinnedPreview::bound`).
#[test]
fn a_tall_pin_leaves_its_side_for_the_widescreen_file_that_follows_it() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 3840,
        bottom: 2160,
    };
    // A pin that went up as a 1000 by 2000 portrait, whose longest side is 2000.
    let space = PinSwapSpace {
        current: (1000, 100, 2000, 2100),
        bound: Some(2000),
        transport_bar: false,
        overlay: true,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!(room, (500, 100, 2500, 2100));

    // The 16:9 file that follows uses all of it: 2000 by 1125, in the middle of the room.
    assert_eq!(
        pin_update_box(room, (1920, 1080), PreviewScale::FitToScreen),
        (500, 538, 2500, 1663)
    );

    // And a portrait that follows a landscape gets the same answer from its own side of it.
    assert_eq!(
        pin_update_box(room, (1080, 1920), PreviewScale::FitToScreen),
        (938, 100, 2063, 2100)
    );
}

/// The scale the tray names decides the box inside the bound: a percentage takes the file's own
/// size, reduced only where the bound cannot hold it, and fit-to-screen fills the bound's side
/// — and the bound is the ceiling for both, so a file can be shown smaller than it, and never
/// larger.
#[test]
fn a_swap_takes_the_scale_setting_and_the_bound_is_its_ceiling() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let space = PinSwapSpace {
        current: (100, 200, 900, 700),
        bound: Some(800),
        transport_bar: false,
        overlay: true,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    let room = pin_swap_room(space, bounds, 96);

    // The room is the bound in both directions, in the middle of the box the pin stands in: a
    // file of any shape may use the whole of the side the user gave the pin.
    assert_eq!(room, (100, 50, 900, 850));

    // A small file at a percentage is its own size, in the middle of that room: what the setting
    // asks for is the file's pixels, not the room's.
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::Percent(100)),
        (300, 325, 700, 575)
    );

    // The same file at fit-to-screen fills the bound's side, its own shape deciding the other.
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::FitToScreen),
        (100, 200, 900, 700)
    );

    // And a file larger than the bound, at the same percentage, is reduced to it rather than
    // drawn at its own pixels.
    assert_eq!(
        pin_update_box(room, (2000, 1000), PreviewScale::Percent(100)),
        (100, 250, 900, 650)
    );
}

/// A bound outlives the display it was measured on: a window carried to a smaller display, or
/// one the desktop was rearranged under, is fitted into the room that is there rather than into
/// the room the bound was given, so a swap cannot put a window back up that the display has no
/// room to show.
#[test]
fn a_bound_larger_than_the_display_is_capped_by_the_room_it_is_on() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1280,
        bottom: 800,
    };
    let space = PinSwapSpace {
        current: (0, 0, 2000, 3000),
        bound: Some(3000),
        transport_bar: true,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };

    // The room of a kind with bands is the work area less the caption and the transport bar,
    // and what stands in the middle of the box the window has now is the bound cut to it — a
    // side longer than the display's own room is bounded by the room.
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!((room.2 - room.0, room.3 - room.1), (1280, 800 - 30 - 30));

    // And what is fitted into it stays inside it: a tall file the size of the bound is taken
    // down to the display rather than standing 3000 pixels tall on an 800 pixel screen.
    let content = pin_update_box(room, (2000, 3000), PreviewScale::Percent(100));
    assert!(
        content.2 - content.0 <= 1280 && content.3 - content.1 <= 800 - 30 - 30,
        "a box larger than the room was given back: {content:?}"
    );
}

/// A pin that went up on a file drawn to its own box — a page of text, a listing, a sound's card
/// — has no bound yet, and the file that follows it is laid out against the whole of the room
/// the display has rather than inside a square of that box: a box the file was *drawn* to is no
/// size to fit anything into, and it is the scale its kind names that decides what comes of it
/// (see `pin_swap_room` and `PinnedPreview::bound`).
#[test]
fn a_pin_with_no_bound_is_fitted_into_the_room_the_display_has() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };

    // A kind whose chrome is drawn over its media: the room is the whole display, wherever the
    // small window the pin went up in stands.
    let space = PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound: None,
        transport_bar: false,
        overlay: true,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!(room, (0, 0, 1920, 1080));

    // A 16:9 file at fit-to-screen fills it — where the box the card left would have shown it
    // at a fraction of the size.
    assert_eq!(
        pin_update_box(room, (1920, 1080), PreviewScale::FitToScreen),
        (0, 0, 1920, 1080)
    );

    // And a percentage is the file's own pixels, inside that room.
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::Percent(400)),
        (160, 40, 1760, 1040)
    );

    // A kind with bands is given the room those leave: the display's work area less the caption
    // and the transport bar.
    let banded = PinSwapSpace {
        current: (760, 440, 1160, 640),
        bound: None,
        transport_bar: true,
        overlay: false,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    assert_eq!(pin_swap_room(banded, bounds, 96), (0, 30, 1920, 1050));
}

#[test]
fn pin_swap_with_fit_to_screen_reduced_does_not_shrink_bound_or_compound() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    // Initial 1920x1080 video pinned at 50% of screen -> 960x540, bound = Some(960).
    let mut current = (480, 270, 1440, 810);
    let bound = Some(960);

    for scale in [
        PreviewScale::FitToScreenReduced(50),
        PreviewScale::FitToScreenReduced(75),
        PreviewScale::FitToScreen,
    ] {
        // Big -> low-res -> big -> portrait -> square -> big: never shrinks below bound.
        let shapes = [
            (640, 360),
            (1920, 1080),
            (1080, 1920),
            (500, 500),
            (320, 180),
            (1920, 1080),
        ];
        let mut last = current;
        for shape in shapes {
            let space = PinSwapSpace {
                current: last,
                bound,
                transport_bar: false,
                overlay: true,
                caption: pinned_caption_height(96, None),
                maximized: false,
                room: bounds,
            };
            let room = pin_swap_room(space, bounds, 96);
            let swap_scale = pin_swap_scale(space.bound, scale);
            last = pin_update_box(room, shape, swap_scale);
            let longest = (last.2 - last.0).max(last.3 - last.1);
            assert_eq!(
                longest, 960,
                "scale {scale:?} shape {shape:?} shrunk bound 960 -> {longest} ({last:?})"
            );
        }
        assert_eq!((last.2 - last.0, last.3 - last.1), (960, 540));
    }

    // Percent(100) still honors own pixels inside bound without upscaling small files.
    let space = PinSwapSpace {
        current,
        bound,
        transport_bar: false,
        overlay: true,
        caption: pinned_caption_height(96, None),
        maximized: false,
        room: bounds,
    };
    let room = pin_swap_room(space, bounds, 96);
    current = pin_update_box(
        room,
        (400, 250),
        pin_swap_scale(space.bound, PreviewScale::Percent(100)),
    );
    assert_eq!((current.2 - current.0, current.3 - current.1), (400, 250));
}

#[test]
fn pin_scaling_mode_until_resized_vs_use_scaling_settings() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let mut pin = PinnedPreview::for_test();
    // Simulate manual resize to 400x225 -> bound = Some(400).
    pin.content = (760, 427, 1160, 652);
    pin.bound = Some(400);
    pin.transport_bar = false;
    pin.overlay = true;
    pin.caption = pinned_caption_height(96, None);
    pin.restore = None;

    // UntilResized keeps the manual bound of 400.
    let until_space = pin_swap_space_for(&pin, PinScalingMode::UntilResized);
    assert_eq!(until_space.bound, Some(400));
    let until_room = pin_swap_room(until_space, bounds, 96);
    let until_box = pin_update_box(
        until_room,
        (1920, 1080),
        pin_swap_scale(until_space.bound, PreviewScale::FitToScreenReduced(50)),
    );
    assert_eq!(
        (until_box.2 - until_box.0, until_box.3 - until_box.1),
        (400, 225)
    );

    // UseScalingSettings ignores prior bound and recomputes fresh from display room at 50%.
    let fresh_space = pin_swap_space_for(&pin, PinScalingMode::UseScalingSettings);
    assert_eq!(fresh_space.bound, None);
    let fresh_room = pin_swap_room(fresh_space, bounds, 96);
    let fresh_box = pin_update_box(
        fresh_room,
        (1920, 1080),
        pin_swap_scale(fresh_space.bound, PreviewScale::FitToScreenReduced(50)),
    );
    assert_eq!(
        (fresh_box.2 - fresh_box.0, fresh_box.3 - fresh_box.1),
        (960, 540)
    );

    // Maximized state is preserved even under UseScalingSettings.
    pin.restore = Some((760, 427, 1160, 652));
    let max_space = pin_swap_space_for(&pin, PinScalingMode::UseScalingSettings);
    assert!(max_space.maximized);
    assert_eq!(max_space.bound, None);
}

/// A box change that the pin's own frame already covers owes it no decode, and the kinds a box lays
/// out again rather than scales are owed one whatever the frame's size is. A page is the first of
/// those as much as a picture is: what the box decides about a PDF, a slide or a book's page is how
/// many pixels the page is drawn at, not what is on it.
///
/// This is the rule the window a user drags small and opens again lives or dies by. The band is the
/// pin's own box and the frame in the media is stretched into it, so a frame decoded for a bigger
/// box is every pixel the smaller box would have been given: decoding the smaller size replaces it,
/// and a window shut small and opened again is then soft from a thumbnail until a whole decode of
/// the file lands. What the frame answers is asked of the frame rather than of the cache, so it holds
/// however many hovers have gone through the cache since (see `box_is_covered`).
///
/// A page of text is the other side of it, and the side that keeps the rule honest: text is drawn at
/// a fixed size, so half the box is half the lines rather than the same page smaller, and a frame of
/// it stretched into a box it was not laid out for is a different pageful rather than a soft one. It
/// is not owed a read for that box either — its own seat has already drawn it — and the listing is
/// the kind left below that is (see `a_page_of_text_answers_its_own_box`).
#[test]
fn a_box_the_frames_pixels_already_cover_owes_the_pin_no_decode() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let held = |kind: MediaType, width: u32, height: u32| {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            *media = Some(static_image_media(
                Arc::new(ImageFrame::new(
                    vec![0u8; (width * height * 4) as usize],
                    width,
                    height,
                    0,
                )),
                kind,
            ));
        }
    };
    let path = PathBuf::from("a-pin-frame.png");
    let owed = |path: &Path, box_: ScreenRegion, road| {
        relayout_pinned_media(path, box_, 96, None, road).is_some()
    };

    // A picture whose frame was decoded for a box the size of a display, dragged small.
    held(MediaType::StaticImage, 1600, 1200);
    assert!(
        !owed(&path, (100, 100, 500, 400), PinRelayoutRoad::BoxChange),
        "a 400x300 box is answered by the 1600x1200 frame the pin already has: it is every pixel \
             that box would have been decoded to, and the frame an enlargement back is stretched \
             from"
    );
    assert!(
        owed(&path, (100, 100, 1900, 1525), PinRelayoutRoad::BoxChange),
        "while a box bigger than the frame is not, and is decoded for"
    );
    assert!(
        owed(&path, (100, 100, 500, 400), PinRelayoutRoad::TakeUp),
        "and a take-up is never covered: the media on screen is the file the pin is leaving, and \
             the size of its frame says nothing about the file arriving"
    );

    // Every raster kind this app draws is covered alike, and a page is one of them: the two differ
    // in what rasterized them and in nothing a box change asks.
    for kind in [
        MediaType::Dds,
        MediaType::Design,
        MediaType::Magick,
        MediaType::StaticImage,
        MediaType::Pdf,
        MediaType::Office,
        MediaType::Libre,
        MediaType::Calibre,
        MediaType::Comic,
    ] {
        held(kind, 1600, 1200);
        assert!(
            !owed(&path, (100, 100, 500, 400), PinRelayoutRoad::BoxChange),
            "{kind:?} is the file rasterized at a box, so a smaller box of it is the frame it \
             already has"
        );
    }

    // And the kinds a box lays out again rather than scales are owed one whatever the frame's size
    // is: half the box is half the lines at the same size, and that smaller pageful is what a frame
    // of such a kind would have been drawn as.
    for kind in [MediaType::Archive, MediaType::Peazip] {
        held(kind, 1600, 1200);
        assert!(
            owed(&path, (100, 100, 500, 400), PinRelayoutRoad::BoxChange),
            "{kind:?} is laid out at the box rather than scaled into it, so its frame is drawn \
             again at the box it is now shown in"
        );
    }

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// **A wheel notch never puts a playing animation back at its first frame**, whatever box the picture
/// has been taken out to: a decode begins the file at its opening frame, so the frame a relayout
/// installs over a GIF is the GIF started again — and where it had got to is the whole of what it was
/// showing. A wheel turned a notch at a time would put it back at the start on every notch it settled
/// at, rather than growing a picture that plays on.
///
/// The band stretches the frame the pin already holds into the box the picture is drawn at, which is
/// the answer a picture that fills its window is given (see `compose_media_into_band`), so the zoom
/// still arrives; what it does not do is re-read the file for it. A box change is the other side of
/// it and is left as it was: a pin put into a box of another size is one the hand asked to be shown
/// at that size, and a take-up has no frame of this file to keep at all.
#[test]
fn a_zoom_does_not_begin_a_playing_animation_again() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let held = |kind: MediaType, width: u32, height: u32| {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            let mut frame = static_image_media(
                Arc::new(ImageFrame::new(
                    vec![0u8; (width * height * 4) as usize],
                    width,
                    height,
                    0,
                )),
                kind,
            );
            // A playhead part-way through the file, which is what a relayout must not spend.
            frame.current_frame = 2;
            *media = Some(frame);
        }
    };
    let path = PathBuf::from("a-playing-frame.gif");
    let owed =
        |box_: ScreenRegion, road| relayout_pinned_media(&path, box_, 96, None, road).is_some();
    for kind in [
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
    ] {
        // A picture wheel has taken past its window is drawn larger than the frame it holds, and
        // one taken back to the fit is drawn smaller: neither is a read of the file.
        held(kind, 400, 300);
        assert!(
            !owed((100, 100, 900, 775), PinRelayoutRoad::Zoom),
            "{kind:?} zoomed in: the frame it holds is stretched into the box the picture is \
             drawn at, because a decode here would be the file read again from its first frame"
        );
        held(kind, 1600, 1200);
        assert!(
            !owed((100, 100, 500, 400), PinRelayoutRoad::Zoom),
            "and {kind:?} zoomed back in with a bigger frame in hand is the same question"
        );
        // And the pin still holds the frame it was playing: nothing was installed over it.
        let playing = CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .map(|media| (media.media_type, media.current_frame))
        });
        assert_eq!(
            playing,
            Some((kind, 2)),
            "{kind:?} keeps playing from where it was, rather than being begun again"
        );
        // A box change and a take-up are not this: both still owe the read. A box change lays the
        // pin out at the size the hand asked for, and a take-up is the pin built whole for a file
        // it has not stood on.
        assert!(
            owed((100, 100, 1900, 1525), PinRelayoutRoad::BoxChange),
            "{kind:?} in a box bigger than its frame is decoded for that box"
        );
        assert!(
            owed((100, 100, 500, 400), PinRelayoutRoad::TakeUp),
            "and {kind:?} taken up is read for the box it is taken up in"
        );
    }
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// **A page of text answers its own box, and the read a box change starts for every other kind is one
/// it is not owed.** The seat of the box change draws the page again at the reader's line, keeping
/// what is selected and the size they put it to (see `relayout_text_for_the_box`), so a read behind it
/// would be the same screenful from the top — and the line `keep_text_place` then carries back onto
/// that frame is the one the next notch scrolls from, which is the jump (see
/// `relayout_pinned_media`).
///
/// A take-up is the other side of it: the pin is being built whole for a file it has not stood on, and
/// the page is drawn in full mode with the gutter only by that read (see `PinRelayoutRoad`).
#[test]
fn a_page_of_text_answers_its_own_box() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // A real page rather than a kind stood on a picture, because what the box change is asked about
    // is the media on screen. It is drawn in full mode with a place in it, which is the state a
    // reader's line is held on.
    let folder = std::env::temp_dir().join("rust-hover-preview-pin-resize");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-under-a-hand.txt");
    std::fs::write(
        &path,
        (0..60).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");
    let options = TextPreviewOptions {
        full_mode: true,
        ..current_text_options()
    };
    let Some(page) = load_text_preview(&path, 400, 300, 96, TEST_SCREEN_HEIGHT, options) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(page);
    }
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.first_line = 20;
        }
    }

    assert!(
        relayout_pinned_media(
            &path,
            (100, 100, 500, 400),
            96,
            None,
            PinRelayoutRoad::BoxChange
        )
        .is_none(),
        "a page of text answers its own box: the seat of the box change has drawn it again at the \
         line the reader was on, and a read here would begin at the first line and leave the frame \
         and the state on two different pages"
    );
    assert!(
        relayout_pinned_media(
            &path,
            (100, 100, 500, 400),
            96,
            None,
            PinRelayoutRoad::TakeUp
        )
        .is_some(),
        "while a take-up is owed one: the pin is built whole for a file it has not stood on, and the \
         page comes up in full mode only from that read"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// **The temporary `RHP_RESIZE_TRACE` diagnostic measures a step only where the machine named it**,
/// which is the whole of what makes it safe to leave in the tree: a run with it unset opens no step,
/// writes no line, and a step that is opened is one a test can read back (see `pin_resize_probe`).
#[test]
fn a_resize_step_is_measured_only_where_the_diagnostic_asked_for_it() {
    pin_resize_probe::stand_the_trace_in(Some(false));
    pin_resize_probe::begin_step((100, 200, 400, 600), true);
    assert!(
        pin_resize_probe::a_step_started().is_none(),
        "nothing is measured where the trace was not asked for"
    );
    pin_resize_probe::end_step();

    pin_resize_probe::stand_the_trace_in(Some(true));
    pin_resize_probe::begin_step((100, 200, 400, 600), true);
    assert!(
        pin_resize_probe::a_step_started().is_some(),
        "and a step is opened where the trace did ask for one"
    );
    pin_resize_probe::forget_the_step();
    pin_resize_probe::stand_the_trace_in(None);
}

/// **A step's line carries the box the pointer asked for, the direction the step went in, and each
/// cost the step paid** — the numbers a future agent reads to see where a step's time went. A cost
/// written as a dash is one nothing measured.
#[test]
fn a_resize_step_writes_its_box_its_direction_and_the_costs_it_paid() {
    let took = |ms: u64| Some(Duration::from_micros(ms * 1000));
    let mut step = pin_resize_probe::a_step_at((100, 200, 400, 600), true);
    step.paint = took(3);
    step.host = took(1);

    let line = pin_resize_probe::a_step_line(&step);
    for field in [
        "box 100,200,300x400",
        "grew",
        "paint 3.000ms",
        "host 1.000ms",
    ] {
        assert!(line.contains(field), "{field} is in the line: {line}");
    }

    // A step that paid none of them says so rather than printing a zero, and one that shrank says
    // that: the two are what a line is read against.
    let mut bare = pin_resize_probe::a_step_at((100, 200, 400, 600), false);
    bare.host = took(1);
    let line = pin_resize_probe::a_step_line(&bare);
    assert!(line.contains("shrank"), "{line}");
    assert!(line.contains("paint - host 1.000ms"), "{line}");
}

/// A pin put back on the display it landed on keeps the pixel box the hand left it in, and a
/// maximized pin is maximized again there rather than given up.
///
/// Crossing two displays of different scales is what this is for, and the two ways it can go are
/// the two assertions first below: a room that has the box shows it exactly as it went in, since
/// nothing here is rescaled by the ratio of the two displays' DPIs, and a room that has not is
/// fitted down to what it does have. A maximized pin is the one case whose box is not the hand's,
/// and its box is its file fitted to the new room rather than the old display's box left standing.
#[test]
fn a_pin_put_back_on_another_display_keeps_its_box_and_a_maximized_one_refits_to_the_room() {
    // A media box carried across, in the pixels the hand left it in: 600 by 400.
    let carried = (2000, 200, 2600, 600);
    let big = ScreenBounds {
        left: 1920,
        top: 0,
        right: 3840,
        bottom: 2160,
    };
    let room = pinned_room(big, 192, false, false, pinned_caption_height(192, None));
    assert_eq!(
        pin_replaced_box(PinMaximize {
            frame: PinFrame::Shaped,
            content: carried,
            restore: None,
            shape: None,
            room,
        }),
        carried,
        "a box the new display has room for was resized by the crossing"
    );
    // Same box landing on display with no room for it: fitted down to that room, and left where
    // it stands — the clamp after this is what pulls one back inside the work area.
    let small = ScreenBounds {
        left: 1920,
        top: 0,
        right: 2320,
        bottom: 400,
    };
    let room = pinned_room(small, 96, false, false, pinned_caption_height(96, None));
    let cut_down = pin_replaced_box(PinMaximize {
        frame: PinFrame::Shaped,
        content: carried,
        restore: None,
        shape: None,
        room,
    });
    assert_eq!(
        (cut_down.0, cut_down.1),
        (carried.0, carried.1),
        "{cut_down:?} was moved, not fitted"
    );
    assert_eq!(
        (cut_down.2 - cut_down.0, cut_down.3 - cut_down.1),
        (400, 267),
        "{cut_down:?} is not the box fitted into room the new display has"
    );
    // And a maximized pin, whose box is the room's fit of the file rather than a size the hand
    // chose — it is still maximized on the display it landed on.
    let display = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let room = pinned_room(display, 96, false, false, pinned_caption_height(96, None));
    let standing_in = (700, 400, 1700, 1000);
    let maximized = pin_replaced_box(PinMaximize {
        frame: PinFrame::Shaped,
        content: standing_in,
        restore: Some(standing_in),
        shape: Some((1920, 1080)),
        room,
    });
    assert_ne!(
        maximized, standing_in,
        "a maximized pin was put back in the box it was maximized from"
    );
    assert_eq!(
        (maximized.2 - maximized.0, maximized.3 - maximized.1),
        (1867, 1050),
        "a maximized pin did not fill the room of the display it landed on"
    );
}

/// **A frame the hand's own message has already painted is not painted again by the tick that
/// follows it**, which is what keeps a resize to one paint a frame.
///
/// A resize commits its step in the message that carried the pointer — the new box, the picture
/// sampled into it and the window's own size are one `UpdateLayeredWindow` (`apply_pin_drag`) — and
/// for a playing picture the tick after it advances a frame and would paint the same window again: two
/// bands of a display's worth of pixels for one of the display's frames, on the one thread that has to
/// advance the animation too. What the tick has to add is a frame the step has not drawn, and one
/// frame of delay spends the hand over an edge cheaper than that.
#[test]
fn a_pin_the_pointer_has_already_painted_is_not_painted_again_by_the_tick() {
    let paints = PIN_PAINTS.load(Ordering::Relaxed);

    assert!(
        the_pin_owes_a_paint(true, false, paints),
        "something to draw, and nothing painted the window since this tick's messages were pumped"
    );
    assert!(
        !the_pin_owes_a_paint(false, false, paints),
        "a tick with nothing to draw paints nothing"
    );
    assert!(
        !the_pin_owes_a_paint(true, true, paints),
        "and a first frame's reveal is its own paint, whatever was painted before it"
    );
    assert!(
        !the_pin_owes_a_paint(true, false, u64::MAX),
        "while a paint that landed after the pump — a resize step's, a swap's — is this frame's \
         paint, so the tick adds nothing to it"
    );
}

/// **A box a playing frame already covers is no read of the file, and the frame keeps playing.** The
/// frames of a GIF or an animated WebP are decoded at a box as a picture's are, so the frames a smaller
/// box would be given are frames the pin already has — and every later enlargement is stretched from
/// those, which is a pin dragged small and opened again played back out of a thumbnail for as long as
/// it stands. A decode would also spend more than sharpness: it begins the file at its first frame
/// (see `keep_animation_place`).
#[test]
fn a_box_a_playing_frame_already_covers_owes_the_resize_no_decode() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // A pin part-way through its file, holding frames decoded at a box the size of a display.
    let held = |kind: MediaType, width: u32, height: u32| {
        let frame = |width: u32, height: u32| {
            Arc::new(ImageFrame::new(
                vec![0u8; (width * height * 4) as usize],
                width,
                height,
                0,
            ))
        };
        let mut media = static_image_media(frame(width, height), kind);
        media.frames = vec![frame(width, height), frame(width, height)];
        media.current_frame = 1;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }
    };
    let playhead = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .map(|media| (media.media_type, media.current_frame))
        })
    };

    let path = PathBuf::from("a-playing-frame.gif");
    for kind in [
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
    ] {
        held(kind, 1600, 1200);
        assert!(
            relayout_pinned_media(
                &path,
                (100, 100, 500, 400),
                96,
                None,
                PinRelayoutRoad::BoxChange
            )
            .is_none(),
            "{kind:?} in a box its own frames cover is every pixel that box would have been \
             decoded to, and the frame an enlargement back is stretched from"
        );
        assert_eq!(
            playhead(),
            Some((kind, 1)),
            "and the frame it was playing is the one still in hand: no decode was asked for it"
        );
        // A box they do not cover is the read that carries the playhead across rather than one that
        // begins the file again (see `keep_animation_place`), and a take-up is the pin built whole
        // for a file it has not stood on.
        assert!(
            relayout_pinned_media(
                &path,
                (100, 100, 1900, 1525),
                96,
                None,
                PinRelayoutRoad::BoxChange
            )
            .is_some(),
            "while {kind:?} in a box bigger than its frames is decoded for it"
        );
    }

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
}

/// **The frame a box change lands on is the one its answer carries the place on**, and the place is
/// the index a frame carries from the file's first frame rather than the index it has among the frames
/// in hand. A decode asked for by a box change begins at the place the pin is at, so its answer is
/// `ANIMATION_STARTUP_FRAMES` frames from there (see `load_animated_gif`) — counting from the front of
/// that answer lands on the place's *number* rather than on the frame the place names, which is the
/// file's first frame of it. And the wait the frame had already served carries with it, or the frame
/// the pin was showing is held for one more of its own delays: a beat of the animation shown twice.
#[test]
fn a_box_change_that_lands_carries_the_place_a_playing_frame_had_got_to() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; (width * height * 4) as usize], width, height, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    // What a streaming loader answers a decode begun at `from` with: the frames from there onward, each
    // carrying where it is in the file.
    let answered = |width: u32, height: u32, from: usize| {
        (from..from + ANIMATION_STARTUP_FRAMES)
            .map(|file_index| frame(width, height, file_index))
            .collect::<Vec<_>>()
    };
    // The pin put back on frames it was already showing, at the place among them it is at and with the
    // wait that place has served.
    let play_to = |frames: Vec<Arc<ImageFrame>>, place: usize, served_ms: u64| {
        let mut playing = static_image_media(Arc::clone(&frames[0]), MediaType::AnimatedGif);
        playing.frames = frames;
        playing.current_frame = place;
        playing.last_frame_time = Instant::now() - Duration::from_millis(served_ms);
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            *media = Some(playing);
        }
    };

    let path = PathBuf::from("a-playing-frame-carried.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The decode the box change asked for is answered at the box it was asked at and installed over the
    // pin's own file: what comes back is where it landed.
    let install = |frames: Vec<Arc<ImageFrame>>| {
        let (answer, answers) = channel();
        let mut decoded = static_image_media(Arc::clone(&frames[0]), MediaType::AnimatedGif);
        decoded.frames = frames;
        answer.send(Some(decoded)).ok();

        let mut relayout = Some(PinRelayout {
            path: path.clone(),
            cancel: Some(Arc::new(AtomicBool::new(false))),
            answer: answers,
            decoded: None,
        });
        assert!(
            take_pin_relayout(&mut relayout),
            "the answer of a relayout standing on the pin's own file is installed"
        );

        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.current_frame,
                    media.current_frame_of_file(),
                    (media.current_width(), media.current_height()),
                    media.last_frame_time.elapsed(),
                )
            })
        })
    };

    // The pin is on the file's fourth frame, 40 ms into a 100 ms delay, and the answer begins there.
    play_to((0..5).map(|index| frame(400, 300, index)).collect(), 3, 40);
    let Some((landed, place, size, served)) = install(answered(800, 600, 3)) else {
        panic!("a frame was installed over the pin's own media");
    };
    assert_eq!(
        (landed, place),
        (3, Some(3)),
        "the place the pin was at is the place the installed run holds it at, which is the answer's \
         first frame standing in the run the pin was already playing rather than counted from a \
         file decoded at its own first frame"
    );
    assert_eq!(
        size,
        (800, 600),
        "of the frames decoded for the box the pin is now drawn at"
    );
    assert!(
        served >= Duration::from_millis(40),
        "and the wait that frame had served is the wait it has, so the beat of the animation is \
         not shown twice"
    );

    // The pin kept playing while the decode was out, so by the time the answer lands the place is one
    // frame on from the one the decode was asked to begin at — and that frame is in hand.
    play_to((0..5).map(|index| frame(400, 300, index)).collect(), 4, 10);
    let Some((landed, place, _, _)) = install(answered(800, 600, 3)) else {
        panic!("a frame was installed over the pin's own media");
    };
    assert_eq!(
        (landed, place),
        (4, Some(4)),
        "the frame carrying the place the pin reached while the decode was out"
    );

    // And a pin whose stream has run on past every frame the answer holds is one the answer waits
    // for: the place the picture has played to is a frame the decode has not reached, and installing
    // the answer's first frame instead would be the picture put back by however long the decode
    // took — which is what the tick after this one is for (see `take_pin_relayout`).
    play_to(
        (0..12).map(|index| frame(400, 300, index)).collect(),
        11,
        10,
    );
    let (answer, answers) = channel();
    let mut behind = static_image_media(frame(800, 600, 3), MediaType::AnimatedGif);
    behind.frames = answered(800, 600, 3);
    // A decode still reading the file: what it answered is not the file entire, and its own stream has
    // not reached the place the pin has played to yet (see `load_animated_gif`).
    behind.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
    behind.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    answer.send(Some(behind)).ok();
    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });
    assert!(
        !take_pin_relayout(&mut relayout),
        "an answer behind the place the pin has played to is held rather than installed"
    );
    assert!(
        relayout.is_some(),
        "and it is kept, still standing on the pin's own file, for the tick its own stream catches \
         up on"
    );
    assert_eq!(
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.current_frame_of_file())
        }),
        Some(11),
        "while the pin goes on showing the frame it had"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A box change's answer is installed when it holds the place the pin has played to**, not when it
/// answers: the decode is asked for at the place the box changed and lands a tick or more later, so
/// the frame it begins with is the frame the pin *was* on, and installing that the moment it arrived
/// put the picture back by however long the decode took — the loop of a few frames seen on every box
/// the frames in hand did not cover (see `take_pin_relayout`). What the pin shows meanwhile is the
/// frame drawn for the box, stretched.
#[test]
fn a_box_change_waits_for_its_answer_to_reach_the_place_the_pin_has_played_to() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; (40 * 30 * 4) as usize], 40, 30, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let place = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .map(|media| (media.current_frame, media.current_frame_of_file()))
        })
    };

    let path = PathBuf::from("a-playing-frame-caught-up.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The pin has played on to the file's eighth frame while the decode begun at its sixth was out.
    let mut playing = static_image_media(frame(5), MediaType::AnimatedGif);
    playing.frames = (5..9).map(frame).collect();
    playing.current_frame = 2;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    let answer_from = |from: usize, to: usize| {
        let (answer, answers) = channel();
        // The answer is decoded for the box the window has been taken to, which is what a box change
        // asks a picture for: one no bigger than the frame in hand is dropped rather than installed
        // (see `take_pin_relayout`).
        let wider = |file_index: usize| {
            let mut frame = ImageFrame::new(vec![0u8; (80 * 60 * 4) as usize], 80, 60, 0);
            frame.file_index = file_index;
            Arc::new(frame)
        };
        let mut decoded = static_image_media(wider(from), MediaType::AnimatedGif);
        decoded.frames = (from..to).map(wider).collect();
        // The decode has answered its startup frames and its stream is still walking the file, which is
        // what a decode behind the picture's own place is (see `load_animated_gif`).
        decoded.all_frames_loaded = Some(Arc::new(AtomicBool::new(false)));
        decoded.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
            queue: VecDeque::new(),
            released: false,
            decoded: false,
            finished: false,
            total_frames: None,
        })));
        answer.send(Some(decoded)).ok();
        answers
    };

    // Short of the place, the answer is held: a frame that plays is not installed behind the picture
    // it is drawn over, whatever box it was decoded for.
    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answer_from(5, 7),
        decoded: None,
    });
    assert!(
        !take_pin_relayout(&mut relayout),
        "an answer that has not reached the place the pin has played to is not installed"
    );
    assert!(
        relayout.is_some(),
        "it is kept, still standing on the pin's own file, for the tick its stream catches up on"
    );
    assert_eq!(
        place(),
        Some((2, Some(7))),
        "and the pin goes on showing the frame it had, which is the place the answer is short of"
    );

    // Its own stream decodes its way up to that place, and then it is the frame installed.
    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answer_from(5, 9),
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "an answer that holds the place is the one installed"
    );
    assert_eq!(
        place(),
        Some((2, Some(7))),
        "on the frame carrying the place the pin had played to, so nothing of the picture is put \
         back by the decode it was asked for"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A place is carried exactly from a pin whose player has given frames back.** The frames behind the
/// playhead are given back to keep a long animation inside its memory window and the file is decoded
/// again from its first frame to loop it (see `release_played_frames`), so the index a frame has among
/// the frames in hand is not where it is in the file — and a resize of such a pin used to give the
/// place up as unreadable rather than carry it. The frame carries its own index, so the place is the
/// same number whichever decode made it.
#[test]
fn a_released_playhead_is_carried_as_exactly_as_a_held_one() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; (width * height * 4) as usize], width, height, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-released-frame-carried.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The pin is on the file's twelfth frame, the frames behind it have been given back, and what is in
    // hand begins at the file's tenth: the playhead's index among them is its own file's index minus
    // ten.
    let mut playing = static_image_media(frame(400, 300, 10), MediaType::AnimatedGif);
    playing.frames = (10..15).map(|index| frame(400, 300, index)).collect();
    playing.current_frame = 2;
    playing.last_frame_time = Instant::now() - Duration::from_millis(40);
    playing.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: VecDeque::new(),
        released: true,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    assert!(
        playing.frames_were_released(),
        "the stream behind this pin has given frames back"
    );
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // The decode the box change asked for answers from the place it was told, and the answer is
    // installed as it is.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(800, 600, 12), MediaType::AnimatedGif);
    decoded.frames = (12..14).map(|index| frame(800, 600, index)).collect();
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "the answer of a relayout standing on the pin's own file is installed"
    );

    let installed = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media.as_ref().map(|media| {
            (
                media.current_frame,
                media.current_frame_of_file(),
                media.current_width(),
                media.last_frame_time.elapsed(),
            )
        })
    });
    let Some((landed, place, width, served)) = installed else {
        panic!("a frame was installed over the pin's own media");
    };
    assert_eq!(
        (landed, place, width),
        (2, Some(12), 800),
        "the file's twelfth frame, which the answer holds as its own first one, standing in the run \
         the pin was playing"
    );
    assert!(
        served >= Duration::from_millis(40),
        "and the wait that frame had served is carried with it"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A box change that asks for a decode no bigger than the frame the pin is already showing is
/// asked for and dropped rather than installed.** A playing frame is laid out at the file's own
/// pixels, so a window taken past those pixels — maximized, or carried to the other display — is a
/// box the frames in hand already fill: what comes back is the same file's frames at the same size,
/// decoded from the place the change was made as it always is, and landing them put the picture back
/// to that place and started the stream over from there. That is the snap back a few frames, and the
/// stall while the stream decodes up to where it was, seen the first time a pin was maximized on
/// either display. The band stretches the frame already playing into the box, as it does for every
/// other step of a resize (see `take_pin_relayout`).
#[test]
fn a_box_change_whose_decode_is_no_bigger_than_the_frame_in_hand_is_dropped() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; (width * height * 4) as usize], width, height, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let place = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .map(|media| (media.current_frame, media.current_frame_of_file()))
        })
    };

    let path = PathBuf::from("a-playing-frame-at-its-own-pixels.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The pin is playing a file decoded at its own pixels, part-way through it.
    let mut playing = static_image_media(frame(800, 600, 3), MediaType::AnimatedGif);
    playing.frames = (3..6).map(|index| frame(800, 600, index)).collect();
    playing.current_frame = 1;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // The answer a box change asks for: the same file's frames, at the same size.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(800, 600, 4), MediaType::AnimatedGif);
    decoded.frames = (4..7).map(|index| frame(800, 600, index)).collect();
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: None,
        answer: answers,
        decoded: None,
    });
    assert!(
        !take_pin_relayout(&mut relayout),
        "an answer no bigger than the frame in hand is not installed"
    );
    assert!(
        relayout.is_none(),
        "and it is let go of rather than waited on: there is nothing for its stream to reach"
    );
    assert_eq!(
        place(),
        Some((1, Some(4))),
        "so the pin goes on showing the frame it had, at the size it had, rather than the place the \
         decode was asked from"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A Win+Shift arrow carries the window and never resizes it**, and the display it is carried to may
/// refuse: a box wider or taller than the display it is going to is left where it is rather than pulled to
/// fit, because the pin's media is drawn at the box it was laid out at and a box another display made it is
/// a picture, a page or a card re-laid-out by a key that was asked to carry it.
///
/// Where it arrives is where it stood: the same offset from the middle of the display it came from, applied
/// to the middle of the one it goes to — and an offset that puts the box past the target's own edges is slid
/// along them, which is the only thing a move may do to a place.
#[test]
fn a_window_is_carried_to_the_display_beside_it_at_the_size_it_has() {
    let desk = RecordedDisplays::desk_of(&[bounds(), right_of_bounds()], 96);

    // A window 400 by 300 in the middle of the first display: the middle of the second is where it lands,
    // at the size it had, which is the whole of what a carry is.
    let centred = (300, 250, 700, 550);
    assert_eq!(
        carried_pin_box(&desk, centred, PinSide::Right),
        Some((1300, 250, 1700, 550)),
        "the same size, the same place relative to the display it stands on"
    );
    assert_eq!(
        carried_pin_box(&desk, (1300, 250, 1700, 550), PinSide::Left),
        Some(centred),
        "and the same the other way round, which is what a carry that changed nothing could not say"
    );

    // An offset that does not fit the target's own room is slid along its edges rather than shrunk against
    // them: a window against the first display's top-left corner arrives against the second's.
    assert_eq!(
        carried_pin_box(&desk, (0, 0, 400, 300), PinSide::Right),
        Some((1000, 0, 1400, 300)),
        "a window in the corner of one display arrives in the same corner of the next"
    );

    // A window the display it is carried to has no room for stays where it is.
    let too_wide = (0, 0, 1200, 300);
    assert_eq!(
        carried_pin_box(&desk, too_wide, PinSide::Right),
        None,
        "a display narrower than the window refuses the move rather than fitting it"
    );

    // And a desk with no display on that side refuses it too.
    let one_display = RecordedDisplays::one_display(bounds(), 96);
    assert_eq!(
        carried_pin_box(&one_display, centred, PinSide::Right),
        None,
        "there is no display on the right of the only one there is"
    );
}

/// A maximize is given up by a carry exactly as it is by a hand's own move, and put back by neither: the
/// window the button arranged is no longer the window that is standing there (see `pin_restore_box`).
#[test]
fn a_maximized_pin_carried_to_another_display_comes_out_unmaximized() {
    let desk = RecordedDisplays::desk_of(&[bounds(), right_of_bounds()], 96);
    let maximized = (0, 0, 920, 740);
    let put_aside = Some((200, 100, 600, 700));

    let carried = carried_pin_box(&desk, maximized, PinSide::Right)
        .expect("the second display has room for the box the maximize arranged");

    assert_eq!(
        pin_restore_box(put_aside, maximized, carried),
        None,
        "a window carried to another display has had its maximize taken from the button that \
         arranged it, so what is left to restore is nothing at all"
    );
}

#[test]
fn translate_restore_rect_preserves_relative_position_and_scales_with_dpi() {
    let from = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let to = ScreenBounds {
        left: 1920,
        top: 0,
        right: 3840,
        bottom: 1080,
    };
    let prev = (200, 100, 600, 500);

    // Same DPI (96 -> 96)
    let translated = translate_restore_rect(prev, from, to, 96, 96);
    assert_eq!(translated, (2120, 100, 2520, 500));

    // Scaling to higher DPI (96 -> 144 = 1.5x)
    let to_144 = ScreenBounds {
        left: 1920,
        top: 0,
        right: 4800,
        bottom: 1620,
    };
    let translated_dpi = translate_restore_rect(prev, from, to_144, 96, 144);
    assert_eq!(translated_dpi.2 - translated_dpi.0, 600);
    assert_eq!(translated_dpi.3 - translated_dpi.1, 600);
}

#[test]
fn a_maximized_pin_carried_to_the_display_beside_re_maximizes_and_translates_restore() {
    let desk = RecordedDisplays::desk_of(&[bounds(), right_of_bounds()], 96);
    let mut media = create_loading_media(800, 600);
    media.media_type = MediaType::StaticImage;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    let b = bounds();
    let maximized = (b.left, b.top, b.right, b.bottom);
    let restore_rect = (b.left + 100, b.top + 100, b.left + 500, b.top + 400);

    let mut pin = overlay_pin(maximized, PinChrome::always());
    pin.restore = Some(restore_rect);
    stand_pin(Some(pin));

    let mut request = None;
    unsafe {
        carry_pinned_window_to_the_display_beside_with(
            HWND(0x1000 as *mut _),
            PinSide::Right,
            &desk,
            &mut request,
        );
    }

    let Some(PreviewMessage::PinBox(new_content)) = request else {
        panic!("moving maximized pin did not emit PinBox");
    };

    let r = right_of_bounds();
    assert!(new_content.0 >= r.left && new_content.2 <= r.right);
    assert!(new_content.1 >= r.top && new_content.3 <= r.bottom);

    let (written_restore, written_content) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            Some((pin.restore, pin.content))
        })
        .expect("pinned state");

    assert_eq!(written_content, new_content);
    let Some(restored) = written_restore else {
        panic!("pin.restore was cleared");
    };
    assert!(restored.0 >= r.left && restored.2 <= r.right);
    assert_eq!(restored.2 - restored.0, 400);
    assert_eq!(restored.3 - restored.1, 300);

    stand_pin(None);
}

/// The second display of the two these tests stand on: the same room, to the right of the first.
fn right_of_bounds() -> ScreenBounds {
    let first = bounds();

    ScreenBounds {
        left: first.right,
        top: first.top,
        right: first.right + (first.right - first.left),
        bottom: first.bottom,
    }
}

/// **The answer a box change installs is a run still being filled, and the flag its decode is
/// stopped by is the flag its stream reads.** A relayout is dropped the moment its answer is taken
/// out of it, and `pin_media_load` hands one arc to the decode thread *and* into the media it
/// answers with as that media's `stream_cancel` — so a stop flag left set on the way out told the
/// media just installed to stop where it stood. What that left on the window was a run holding
/// nothing but its startup frames and marking itself fully loaded with the file's head never
/// among them: a picture that never wraps and never leaves the frame the box change found it on
/// (see `frame_of_file_start` and `advance_frame`).
#[test]
fn an_installed_answer_leaves_the_stream_it_brought_running() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame =
            ImageFrame::new(vec![0u8; (width * height * 4) as usize], width, height, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-frame-installed-while-it-streams.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The pin is part-way through its file, on frames a box the window no longer has was decoded for.
    let mut playing = static_image_media(frame(400, 300, 40), MediaType::AnimatedGif);
    playing.frames = (40..42).map(|index| frame(400, 300, index)).collect();
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // The answer, and the stop flag its decode holds — the same arc the media it answers with
    // carries, which is what `pin_media_load` hands both of them. It is a decode of a bigger box, so
    // it carries pixels the frame in hand does not and is installed rather than dropped (see
    // `take_pin_relayout`).
    let cancel = Arc::new(AtomicBool::new(false));
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(800, 600, 41), MediaType::AnimatedGif);
    decoded.frames = (41..43).map(|index| frame(800, 600, index)).collect();
    decoded.stream_cancel = Some(Arc::clone(&cancel));
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::clone(&cancel)),
        answer: answers,
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "the answer of a relayout standing on the pin's own file is installed"
    );
    assert!(relayout.is_none(), "and the ask it answered goes with it");
    assert!(
        !cancel.load(Ordering::Acquire),
        "the flag its decode was stopped by is not the flag its stream is stopped by"
    );

    let streaming = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media.as_ref().map(|media| {
            (
                media.current_frame_of_file(),
                media
                    .stream_cancel
                    .as_ref()
                    .is_some_and(|cancel| cancel.load(Ordering::Acquire)),
            )
        })
    });
    assert_eq!(
        streaming,
        Some((Some(40), false)),
        "the installed media opens on the place the pin was at — the frame of it the pin already \
         held, with the answer's own frames taking their places in the run that was there — and the \
         stream that answers for the rest of the file is still walking it"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A place a hand names after a resize is the place the picture goes to.** A box change asks for a
/// decode at the box the window now has, and that decode answers `ANIMATION_STARTUP_FRAMES` frames
/// from the place the pin was at — a picture whose run begins four frames past where the file does
/// and stops there until the rest of it arrives. Taken as the whole of the run, every place the file
/// has but that little run does not is a place a hand cannot reach: a click on the track names one,
/// and the picture is left standing on the nearest frame of a run that is a thumbnail of the file's
/// middle. So the run the pin was playing is kept around the answer, and the answer's own frames
/// take the places in it they name (see `keep_animation_place` and `MediaData::sync_shared_frames`).
#[test]
fn a_place_a_hand_names_after_a_resize_is_the_place_the_picture_goes_to() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], width, height, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-place-named-after-a-resize.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    // The pin had played to the file's 140th frame, out of the whole of a run it was decoding.
    let mut playing = static_image_media(frame(400, 300, 0), MediaType::AnimatedGif);
    playing.frames = (0..300).map(|index| frame(400, 300, index)).collect();
    playing.current_frame = 140;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // The answer the box change's own decode brings: the file's frames from the 140th onward, at the
    // box the window has now.
    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(800, 600, 140), MediaType::AnimatedGif);
    decoded.frames = (140..142).map(|index| frame(800, 600, index)).collect();
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "the answer of a relayout standing on the pin's own file is installed"
    );

    // Every place the file has is a place the run holds, so a hand that names one is shown it rather
    // than the nearest frame of the little run the answer brought.
    let place = |target: usize| {
        // Asked first, and the lock taken only for what it left: `show_the_frame_of` takes the
        // media's own lock itself, and a lock held across it is one this thread already owns.
        let exact = show_the_frame_of(&path, target);
        let mut current = CURRENT_MEDIA.lock().expect("media");
        let media = current.as_mut().expect("a media");
        (
            exact,
            media.current_frame_of_file(),
            media.current_width(),
            media.frames.len(),
            media
                .frames
                .iter()
                .filter(|frame| frame.file_index == target)
                .count(),
        )
    };

    assert_eq!(
        place(300 - 1),
        (true, Some(299), 400, 300, 1),
        "the file's last frame is a place the run holds, at the size the pin had decoded it at and \
         stretched into the box the window is now drawn at"
    );
    assert_eq!(
        place(80),
        (true, Some(80), 400, 300, 1),
        "and one from before the resize is the frame the pin already had of it — the size the window \
         was, standing in the place it has in the file — rather than a place the run no longer holds"
    );
    assert_eq!(
        place(140),
        (true, Some(140), 800, 300, 1),
        "while the place the pin came to rest on is answered by the frame the decode drew for this \
         box, which takes that place rather than standing beside it"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **And every place after a resize is a place the playhead can be put down on by the stream that is
/// still filling the run.** The decode answers the frames from the place it was asked to begin at and
/// then goes on down the file — so a frame that lands takes the place it names rather than being
/// pushed beside the one already there, which is what keeps a hand's place among the frames the box
/// drew for and not among duplicates of them (see `MediaData::sync_shared_frames`).
#[test]
fn a_frame_the_stream_answers_after_a_resize_takes_its_place_in_the_run() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let frame = |width: u32, height: u32, file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], width, height, 0);
        frame.file_index = file_index;
        Arc::new(frame)
    };

    let path = PathBuf::from("a-frame-landed-later.gif");
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::always());
    pin.path = path.clone();
    stand_pin(Some(pin));

    let mut playing = static_image_media(frame(400, 300, 0), MediaType::AnimatedGif);
    playing.frames = (0..300).map(|index| frame(400, 300, index)).collect();
    playing.current_frame = 140;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    let (answer, answers) = channel();
    let mut decoded = static_image_media(frame(800, 600, 140), MediaType::AnimatedGif);
    decoded.frames = (140..142).map(|index| frame(800, 600, index)).collect();
    decoded.shared_frames = Some(Arc::new(Mutex::new(StreamedFrames {
        queue: (142..144)
            .map(|index| {
                let mut frame = ImageFrame::new(vec![0u8; 4], 800, 600, 0);
                frame.file_index = index;
                frame
            })
            .collect(),
        released: false,
        decoded: false,
        finished: false,
        total_frames: None,
    })));
    answer.send(Some(decoded)).ok();

    let mut relayout = Some(PinRelayout {
        path: path.clone(),
        cancel: Some(Arc::new(AtomicBool::new(false))),
        answer: answers,
        decoded: None,
    });
    assert!(
        take_pin_relayout(&mut relayout),
        "the answer of a relayout standing on the pin's own file is installed"
    );

    let (count, at_142, place) = {
        let mut current = CURRENT_MEDIA.lock().expect("media");
        let media = current.as_mut().expect("a media");
        let before = media.frames.len();
        media.sync_shared_frames();
        let at = media
            .frames
            .iter()
            .find(|frame| frame.file_index == 142)
            .map(|frame| frame.width);
        (before, at, media.current_frame_of_file())
    };
    assert_eq!(
        (count, at_142, place),
        (300, Some(800), Some(140)),
        "the frames that arrive are placed in the run rather than pushed beside it: the count is the \
         whole file once, and the frame of the 142nd place is the one the box drew, with the playhead \
         left on the place it was"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous;
    }
    stand_pin(previous_pin);
}

/// **A box change no longer decodes a playing frame above the file's own pixels**, which is what an
/// animation maximized on a large display showed as slow motion: a `.webp` pinned on one display,
/// dragged to a bigger one, maximized — the decoder asked for millions of invented pixels a frame
/// could not keep up with its own authored delay, and the playhead advanced at the decode's rate.
/// A zoom is the other road that reads its own pixels, and the answer there was already this one;
/// and a take-up reads them too, because a pin taken up on a picture that plays is the same run of
/// held frames (see `the_scale_a_road_lays_out_at` and `compose_media_into_band`).
///
/// The kinds are the ones a box gives another *size* to and a frame of which is not composited by
/// somebody else: a film is a player's window whatever its box, so no scale here reaches it.
#[test]
fn a_road_lays_an_animation_out_at_its_own_pixels_and_a_page_out_at_its_box() {
    let animations = [
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
    ];
    let laid_out_for_the_box = [
        MediaType::StaticImage,
        MediaType::Dds,
        MediaType::Pdf,
        MediaType::Office,
        MediaType::Text,
        MediaType::Archive,
        MediaType::Peazip,
        MediaType::Design,
        MediaType::Magick,
        MediaType::Libre,
        MediaType::Calibre,
        MediaType::Comic,
        MediaType::NativeVideo,
        MediaType::Audio,
    ];

    for kind in animations {
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::Zoom, Some(kind)),
            PreviewScale::Percent(100),
            "a wheel turned past the window is the picture laid out for its own pixels, whatever it \
             is — and a frame that plays is not even decoded for it"
        );
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::BoxChange, Some(kind)),
            PreviewScale::Percent(100),
            "a box change of a frame that plays is its own pixels too, so a window maximized on a \
             display bigger than the file stretches the frame it holds rather than decoding one \
             larger than anything the file has"
        );
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::TakeUp, Some(kind)),
            PreviewScale::Percent(100),
            "and a pin taken up on one is read at its own size too: a window it was dragged out to \
             is a picture scaled into it, not a decode of it at that size — which is the same run of \
             held frames a box change is"
        );
    }

    for kind in laid_out_for_the_box {
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::BoxChange, Some(kind)),
            PreviewScale::FitToScreen,
            "a still picture, a page, a listing, a card or a film is laid out for the box its \
             window is at, exactly as it was"
        );
    }

    // And a film is placed by its player rather than decoded here at all, so the scale is never asked
    // of it — the two kinds the browser draws answer the same for the same reason.
    for kind in [
        MediaType::Video,
        MediaType::EngineSvg,
        MediaType::EngineFont,
    ] {
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::BoxChange, Some(kind)),
            PreviewScale::FitToScreen,
            "{kind:?} is drawn in a window of its own, and a box change moves that window"
        );
    }

    // A zoom reads its own pixels whatever the road is asked of, which is the rule a box change has
    // now been brought into line with for the one kind a decode is paid per frame for.
    for kind in laid_out_for_the_box {
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::Zoom, Some(kind)),
            PreviewScale::Percent(100),
            "a wheel past the window lays {kind:?} out for its own pixels"
        );
    }

    // No media at all is a pin that has nothing on screen yet: the room is the only answer there is.
    for road in [PinRelayoutRoad::TakeUp, PinRelayoutRoad::BoxChange] {
        assert_eq!(
            the_scale_a_road_lays_out_at(road, None),
            PreviewScale::FitToScreen,
            "a pin with no media yet is laid out for the room rather than for pixels nothing has"
        );
    }
}
