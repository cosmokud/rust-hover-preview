use super::*;

/// Per-axis growth direction of a resize step (`src/ui/preview_window/pin_geometry.rs::a_resize_step_grows`).
///
/// CONTRACT: true iff either axis extent grew (`now` wider or taller than `was`); per axis, not by area
/// or containment, so a box pulled wider while shorter still counts as growth. Equal extents -> false.
/// ORDER: selects the commit order in `src/ui/preview_window/pin_geometry.rs::apply_pin_drag`: growth
/// paints the pin (`render_pinned_preview_at`) before `place_pinned_siblings`; shrink (and equal, where
/// both commits write the same box) places siblings first.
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
        "and a box pulled wider with height unchanged, because the side it exposes is the one the \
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
    // 400x300 media dragged 200 px by its right edge: Shaped frame scales both axes by the same
    // factor (600x450, 1.5x), keeps the undragged left edge (x=400), and grows around the old
    // vertical centre line (y centre 450).
    let content = dragged(edge(false, false, true, false), 200, 0);
    assert_eq!(content, (400, 225, 1000, 675));
    assert_eq!(
        (content.2 - content.0) as f64 / (content.3 - content.1) as f64,
        400.0 / 300.0,
        "the media keeps its shape"
    );

    // Left edge, dx -200: grows leftward; undragged right edge stays at x=800.
    assert_eq!(
        dragged(edge(true, false, false, false), -200, 0),
        (200, 225, 800, 675)
    );

    // Vertical edges keep the horizontal centre line; bottom/top edges pin the opposite edge.
    assert_eq!(
        dragged(edge(false, false, false, true), 0, 150),
        (300, 300, 900, 750)
    );
    assert_eq!(
        dragged(edge(false, true, false, false), 0, -150),
        (300, 150, 900, 600)
    );

    // Corner: of the width-driven and height-driven aspect candidates, the one with smaller
    // squared error to the wanted (600, 330) wins (before room clamps).
    assert_eq!(
        dragged(edge(false, false, true, true), 200, 30),
        (400, 300, 1000, 750)
    );
    // Undragged corner (bottom-right, 800,600) stays fixed.
    assert_eq!(
        dragged(edge(true, true, false, false), 100, 75),
        (500, 375, 800, 600),
        "the bottom-right corner of the box did not move"
    );
}

/// A corner dragged up against the room's edge follows the hand one pixel at a time and stops at the edge.
///
/// GOTCHA (corner jump): `resize_pinned_content` (`src/ui/preview_window/pin_geometry.rs`) compares the
/// width-driven and height-driven corner candidates BEFORE room clamps, then scales both sides by one
/// uniform share (`min(ceiling/w, ceiling/h, 1)`). Comparing after clipping them to the room alternates
/// between an edge box and a box well inside it while the hand moves a pixel - snapping seen only at a
/// room edge.
#[test]
fn a_corner_dragged_against_the_room_stops_at_its_edge_and_never_jumps_to_it() {
    // Bug repro fixture: 516x730 media box at (1092,323)-(1608,1053), top-right corner dragged up
    // and right (dx=+travel, dy=-travel) until the room's top (0) and right (1836) are reached.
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
        // One more pixel of hand on each edge per step: top up, right right.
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

    // The drag reaches the room's own top and right edges.
    assert_eq!(
        (previous.1, previous.2),
        (0, 1836),
        "the corner stopped short of the room's own edge: {previous:?}"
    );
}

/// `pin_update_box` contract: the arriving file gets the largest box of its own aspect fitting the
/// room at the given scale, centred in it (never past the room, aspect within tolerance, centred
/// within 1 px), so the drawn shape is the new file's rather than the outgoing file's.
/// XREF: `src/ui/preview_window/pin_swap.rs::pin_update_box`, `src/ui/preview_window/pin_model.rs::pinned_media_box`.
#[test]
fn a_swap_fits_the_new_shape_into_the_box_the_pin_has() {
    // Room 800x500 at (100,200)-(900,700); window chrome irrelevant here.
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

/// A swap is fitted into the pin's bound (a longest-side square), not the previous file's box, so
/// walking files of different shapes never shrinks the window step by step; the bound is one side, so
/// a shape the pin was never given still gets the whole of it (the tall file gets 800 px of height).
/// XREF: `src/ui/preview_window/pin_swap.rs::pin_swap_room`, `PinnedPreview::bound` (`src/ui/preview_window/pin_model.rs`).
#[test]
fn a_swap_is_fitted_into_the_bound_rather_than_the_box_the_last_file_left() {
    // Pin up at 800x500 with bound = Some(800) (its longest side); the current box (100,200)-
    // (900,700) is kept as the swap centre.
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let bound = 800;
    let mut current = (100, 200, 900, 700);
    let centre = ((current.0 + current.2) / 2, (current.1 + current.3) / 2);

    // Mixed shapes; FitToScreen fills the bound square's long side whatever the file's own pixels.
    let shapes = [(1920u32, 1080u32), (1080, 1920), (4000, 400), (100, 100)];

    // Two passes over the same files: every file's box must be identical in both passes.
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

/// A maximized pin fits every file it walks to against the display's room, not the previous file's box.
///
/// GOTCHA: measuring a maximized swap against the box the last file left ratchets the window down on
/// every step (16:9 into 16:9, then 9:16 into that, then 1:1 into that, ...) while the caption keeps
/// drawing the restore glyph, because the maximize is a state about the room and was never given up.
/// XREF: `src/ui/preview_window/pin_swap.rs::pin_update_content_measured` maximized arm.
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

    // Room the maximized pin lays out in: display 1920x1080 less the 30 px caption
    // (`src/ui/preview_window/pin_model.rs::pinned_room`, non-overlay).
    let room = pinned_room(bounds, 96, false, false, pinned_caption_height(96, None));

    // Wide, tall, square, strip, wide again: the shape order that exposes the ratchet.
    let shapes = [
        (1920u32, 1080u32),
        (1080, 1920),
        (1000, 1000),
        (4000, 400),
        (1920, 1080),
    ];

    // One real PNG per shape so the measure answers a size rather than the WAITING_BOX wait
    // (`src/ui/preview_window/pin_swap.rs::pin_swap_awaits`, `src/ui/preview_window/dimensions.rs::picture_box`).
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
            // Hold the picture's own box under MeasureScope::File so picture_box answers at once:
            // a real off-thread measure would return (WAITING_BOX, WAITING_BOX) first
            // (`src/ui/preview_window/dimensions.rs::picture_box`).
            hold_box(
                &path,
                &file_version(&path),
                &MeasureScope::File,
                Some((*width, *height)),
            );
            path
        })
        .collect();

    // Walk the folder carrying each laid-out box into the next `current` (as production
    // `pin_swap_space` reads pin.content), across laps too: a maximized swap measuring against
    // the last box shrinks every step and every lap, which is the bug.
    // INVARIANT: a walk restarted from the room each lap would ratchet identically per lap and
    // look stable, so `current` is carried through rather than reset.
    // Three laps is enough to see the ratchet; each step is one fit of one shape.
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
                // Same room production builds (`pin_swap_space_for` -> pinned_room: display
                // less caption), not the bare display, or the test fits its own fixture.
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

    // Every lap of the same five files must match; under the ratchet each lap comes back
    // smaller, shrinking away under a caption that still draws the restore glyph.
    assert_eq!(
        laps[0], laps[1],
        "a maximized window was given a different box the second time a file was shown"
    );
    assert_eq!(
        laps[1], laps[2],
        "a maximized window kept shrinking over a third lap of the same files"
    );

    // A 16:9 file fills the room's height: room is 1920x1050 (display 1080 less the 30 px
    // caption), and 16:9 of 1050 = 1866.67 -> 1867 wide (`scale_dimensions` rounds up to the room edge).
    assert_eq!(
        laps[0][0],
        (1867, 1050),
        "a maximized pin's own 16:9 file no longer fills the room"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A maximized pin fits a file smaller than the room UP to the room, not at its hover percentage.
///
/// CONTRACT: the maximize fit scales up as well as down (`src/ui/preview_window/pin_model.rs::pinned_media_box`
/// with `FitToScreen`) and a maximized swap lays out by the same rule. A kept Percentage would draw a
/// 400x300 file at 400x300 while the caption still draws the restore glyph: maximized button,
/// unmaximized preview.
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

    // Room the maximized pin lays out in: display less the caption
    // (`src/ui/preview_window/pin_model.rs::pinned_room`, non-overlay).
    let room = pinned_room(bounds, 96, false, false, pinned_caption_height(96, None));

    // 400x300 is smaller than the room in both directions: the one case where a percentage of
    // its own size and a fit to the room disagree.
    let path = folder.join("400x300.png");
    image::save_buffer(
        &path,
        &vec![0x40u8; (400 * 300 * 3) as usize],
        400,
        300,
        image::ExtendedColorType::Rgb8,
    )
    .expect("a written picture");

    // Hold the picture's own box under MeasureScope::File so `picture_box` answers at once
    // instead of WAITING_BOX from an off-thread measure.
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

    // Room 1920x1050; a 4:3 picture is height-bound: 1050 high, 4:3 of that = 1400 wide
    // (not the 400x300 of its own-pixel percentage).
    assert_eq!(
        (laid_out.2 - laid_out.0, laid_out.3 - laid_out.1),
        (1400, 1050),
        "a maximized window's small file is fitted to the room, up as well as down"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `PinCommand::ResetSize` (`src/ui/preview_window/pin_geometry.rs::reset_pinned_size`) gives the window
/// what a fresh take-up of the file would get at current settings: the file measured as its kind is
/// measured, fitted into the pin's chrome-inset room at the kind's configured share, centred; writes
/// `pin.bound` = longest side of that box (ceiling for files swapped in later) and clears `pin.restore`.
///
/// The size comes from the scaling SETTING, not the current window box: 200x150 pulled box -> 400x300
/// at `Percent(100)`, 800x600 pulled box -> 200x150 at `Percent(50)`.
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

    // Hold the picture's own box under MeasureScope::File so `picture_box` answers at once
    // instead of WAITING_BOX from an off-thread measure.
    hold_box(
        &path,
        &file_version(&path),
        &MeasureScope::File,
        Some((400, 300)),
    );

    // Pin showing the picture, pulled by hand to a box in the work area's corner (loop over both
    // pulled sizes below); `overlay_pin` sets `bound` to the box's longest side as a resize drag
    // would, and `restore: Some(..)` = maximized, which the reset must clear
    // (`src/ui/preview_window/tests.rs::overlay_pin`).
    let room = work_area_at(0, 0);
    let pulled_small = (room.left, room.top, room.left + 200, room.top + 150);
    let pulled_wide = (room.left, room.top, room.left + 800, room.top + 600);

    // Media behind the pin so `pin_media_is_alive` answers true: a None `CURRENT_MEDIA` ends the pin
    // with `Reason::MediaGone` and overwrites the reset's PinBox request
    // (`src/ui/preview_window/pin_lifecycle.rs::pin_media_is_alive`).
    let mut media = create_loading_media(400, 300);
    media.media_type = MediaType::StaticImage;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // One reset through the loop's own command drain (`pin_command_request`), where a double-click's
    // `ask_pin(PinCommand::ResetSize)` is answered
    // (`src/ui/preview_window/pin_input.rs::press_carries_the_pin`,
    // `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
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

        // Pin is overlay chrome (`overlay_pin` -> for_test overlay: true), so pinned_room leaves the
        // room = work area; margins are asserted against `work_area_at(0, 0)` rather than hard-coded.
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

/// `reset_pinned_size` writes `pin.bound` = longest side of the reset box (as `apply_pin_drag` does for
/// a resize and `toggle_pin_maximized` for a maximize), replacing the old bound and `pin.restore`;
/// files swapped in afterwards are fitted into that bound.
/// XREF: `src/ui/preview_window/pin_geometry.rs::reset_pinned_size`.
#[test]
fn a_reset_box_is_the_bound_the_files_after_it_are_fitted_into() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Media behind the pin so `pin_media_is_alive` stays true and keeps the reset's PinBox request
    // (a None `CURRENT_MEDIA` ends the pin with `Reason::MediaGone`).
    let mut media = create_loading_media(200, 150);
    media.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // Pin pulled to 200x150 with an unrelated `bound = Some(800)` and `restore = Some(..)` standing:
    // the reset must replace both. `PinFrame::None` (sound card) skips the measure in
    // `reset_pinned_size`, so the kept box is the current content size (200x150), centred.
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

    // A 16:9 file swapped in afterwards fills the bound square: its long side = bound.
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

/// A sound card (`PinFrame::None`) keeps its current content size on reset and is only re-centred
/// (`reset_pinned_size` skips the measure for `PinFrame::None`); bound/restore are written as for any
/// reset. A card is never re-measured at a scale it was not taken up at.
#[test]
fn a_card_is_given_the_middle_and_keeps_the_size_it_is_drawn_at() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Card at 320x96 in the work area's corner, on a temp path that does not exist: any measure
    // would yield a wait (WAITING_BOX) rather than a size, so the reset must take none.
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

/// Reset centres the whole window, not the card: `reset_pinned_size` subtracts `playlist_rows` from
/// `room.bottom`, so the card sits half the band's height higher and the window (card + band) is
/// centred in the work area.
#[test]
fn a_pair_counts_the_band_under_a_card_when_it_puts_the_window_in_the_middle() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 320, room.top + 96);
    let mut pin = sound_pin();
    pin.content = content;
    // Sound pin: caption 0 and no transport band
    // (`src/ui/preview_window/pin_lifecycle.rs::pin_shows_an_audio_card`), so window_box is card +
    // playlist band only.
    pin.caption = 0;
    pin.path = std::env::temp_dir().join("a-card-with-a-band-under.flac");
    stand_pin(Some(pin));

    let mut media = create_loading_media(320, 96);
    media.media_type = MediaType::Audio;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }

    // Raise the playlist band (`pin_playlist::toggle`; OPEN is process-global); the window grows
    // taller than the card by the band's rows.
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

    // The centred unit is the window (= card + band); its top/bottom margins must match.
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

    // Close the band again: OPEN/HEIGHT are process-global state shared with sibling tests.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// `pin_maximize_decided` is a toggle: both presses change the state.
///
/// CONTRACT: `restore == None` -> maximize to the room and remember the old box (`Some(content)`);
/// `restore == Some(prev)` -> restore (fit current shape into `prev`, centred in room) and give the
/// box up (`None`). Incoming and outgoing `restore` never agree for the same press.
///
/// GOTCHA: a compare-and-write guard must compare against the INCOMING restore (`toggle_pin_maximized`
/// snapshots `maximize = restore`); guarding on the outgoing value never matches, so the button
/// silently does nothing in both directions.
/// XREF: `src/ui/preview_window/pin_geometry.rs::{pin_maximize_decided, toggle_pin_maximized}`.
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

    // First press (restore None): 16:9 fitted to the 1920x1050 room (1867x1050), old box remembered.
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

    // Second press on the state the first wrote (restore Some): box restored, restore cleared (None).
    let (restored, given_up) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: maximized,
        restore: remembered,
        shape: Some(wide),
        room,
    });

    assert_eq!(given_up, None, "a restore left a maximize behind");

    // Property: restore_in != restore_out for both press directions (None -> Some, Some -> None),
    // which is what makes a guard on the outgoing value dead code and a guard on the incoming
    // state meaningful (`toggle_pin_maximized`).
    for (restore_in, restore_out) in [(None, remembered), (remembered, given_up)] {
        assert_ne!(
            restore_in, restore_out,
            "a press of the maximize button left the pin exactly as it found it"
        );
    }

    // Restore re-fits the current file's shape into the user's pre-maximize box (`pin_restored_box`),
    // never returns the maximized box, and is deterministic for the same file and box.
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

    // Third press reads the restore the second wrote (None) and maximizes again -> same box.
    let (again, _) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: restored,
        restore: given_up,
        shape: Some(wide),
        room,
    });
    assert_eq!(again, maximized, "the button is not a toggle");

    // PinFrame::Free has no shape to fit: maximize = the whole room (1920x1050).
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

/// `pin_restored_box` gives the file on screen on restore down a box of ITS OWN shape, bounded by
/// the user's pre-maximize box and centred in the current room.
///
/// The stored restore box belongs to whatever was on screen at maximize time; a pin that walked to
/// another shape and then restores would be stretched into the old shape's box if the box were
/// replayed verbatim. The size stays bounded by the user's box; only the aspect is the current file's.
/// XREF: `src/ui/preview_window/pin_geometry.rs::pin_restored_box`.
#[test]
fn a_restore_down_gives_the_file_on_screen_a_box_of_its_own_shape() {
    let room = ScreenBounds {
        left: 0,
        top: 30,
        right: 1920,
        bottom: 1080,
    };

    // User's pre-maximize box 1000x600 and the 16:9 file that was in it; `fitted_before` is the
    // file's shape fitted into that box (1000x563).
    let chosen = (700, 400, 1700, 1000);
    let before = (1920u32, 1080u32);

    // File walked to since: 9:16 portrait, nothing like the box's shape; the restored aspect must
    // follow the file, not the box.
    let after = (1080u32, 1920u32);

    // Idempotent: restoring the same file into the box it was fitted to returns that box unchanged.
    let fitted_before = pin_restored_box(before, chosen, room);
    assert_eq!(
        pin_restored_box(before, fitted_before, room),
        fitted_before,
        "a restore of the file a box was fitted to moved it"
    );

    let restored = pin_restored_box(after, chosen, room);
    let (width, height) = (restored.2 - restored.0, restored.3 - restored.1);

    // Rounded aspect ratio must equal the file's (1080/1920 = 0.56 -> 1): a verbatim 1000x600 box
    // would give 1.67, ~3x too wide.
    assert_eq!(
        (width as f32 / height as f32).round(),
        (after.0 as f32 / after.1 as f32).round(),
        "a tall file was restored into a wide box and would be drawn stretched"
    );

    // Fitted inside the user's pre-maximize size per axis (pin_restored_box contract).
    assert!(
        width <= chosen.2 - chosen.0 && height <= chosen.3 - chosen.1,
        "a restore grew the window past the size the user had: {restored:?}"
    );

    // A 600x600 square in a 600x600 restore box returns exactly that size, centred in room
    // (0,30,1920,1080) -> (660,255,1260,855).
    let square = (600u32, 600u32);
    assert_eq!(
        pin_restored_box(square, (0, 0, 600, 600), room),
        (660, 255, 1260, 855),
        "a square file in a square box comes back at that size"
    );
}

/// A portrait pin's bound (longest side, 2000) is left whole for later files: a 16:9 file gets
/// 2000x1125, where fitting it into the pin's 1000x2000 box would give 1000x563 (half the side).
/// XREF: `PinnedPreview::bound` (`src/ui/preview_window/pin_model.rs`), `src/ui/preview_window/pin_swap.rs::pin_swap_room`.
#[test]
fn a_tall_pin_leaves_its_side_for_the_widescreen_file_that_follows_it() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 3840,
        bottom: 2160,
    };
    // Portrait pin 1000x2000 at (1000,100)-(2000,2100); bound = 2000.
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

    // 16:9 file fills the bound square: 2000x1125, centred on the pin's centre (1500,1100).
    assert_eq!(
        pin_update_box(room, (1920, 1080), PreviewScale::FitToScreen),
        (500, 538, 2500, 1663)
    );

    // 9:16 file is height-bound by the bound: 1125x2000, centred on the same point.
    assert_eq!(
        pin_update_box(room, (1080, 1920), PreviewScale::FitToScreen),
        (938, 100, 2063, 2100)
    );
}

/// The tray scale decides the box inside the bound: `Percent(n)` = n% of the file's own pixels
/// capped at fit; `FitToScreen` fills the bound's side. The bound is the ceiling for both: a file
/// can be shown smaller than the bound, never larger.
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

    // pin_swap_room gives an 800x800 bound square centred on the pin's current box centre
    // (500,450): (100,50)-(900,850).
    assert_eq!(room, (100, 50, 900, 850));

    // 400x250 at Percent(100): own pixels, centred in the room -> (300,325)-(700,575).
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::Percent(100)),
        (300, 325, 700, 575)
    );

    // Same file at FitToScreen fills the bound's side: 800x500, centred -> (100,200)-(900,700).
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::FitToScreen),
        (100, 200, 900, 700)
    );

    // 2000x1000 at Percent(100) is capped at fit: 800x400, centred -> (100,250)-(900,650).
    assert_eq!(
        pin_update_box(room, (2000, 1000), PreviewScale::Percent(100)),
        (100, 250, 900, 650)
    );
}

/// `pin_swap_room` caps the bound per axis by the display room it stands on now, so a bound that
/// outlives its display (carry to a smaller or rearranged display) cannot place a window larger than
/// that room.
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

    // Bands kind: pinned_room = work area (1280x800) less caption 30 top and transport 30 bottom
    // = 1280x740; bound 3000 is cut to that per axis, centred on the pin's box centre (1000,1500).
    let room = pin_swap_room(space, bounds, 96);
    assert_eq!((room.2 - room.0, room.3 - room.1), (1280, 800 - 30 - 30));

    // 2000x3000 at Percent(100) capped at fit -> stays inside 1280x740 (493x740).
    let content = pin_update_box(room, (2000, 3000), PreviewScale::Percent(100));
    assert!(
        content.2 - content.0 <= 1280 && content.3 - content.1 <= 800 - 30 - 30,
        "a box larger than the room was given back: {content:?}"
    );
}

/// A pin with `bound == None` (keeps-its-box kinds: text, archive/Peazip listing, sound card;
/// `pin_bound_after` derives no bound for them) lays the next file out in the whole display room,
/// not a square of its drawn box; the arriving kind's own scale still applies.
/// XREF: `src/ui/preview_window/pin_swap.rs::{pin_swap_room, pin_bound_after}`.
#[test]
fn a_pin_with_no_bound_is_fitted_into_the_room_the_display_has() {
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };

    // Overlay kind: pinned_room returns the work area unchanged -> room is the whole 1920x1080 display.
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

    // 16:9 at FitToScreen fills the room: (0,0)-(1920,1080).
    assert_eq!(
        pin_update_box(room, (1920, 1080), PreviewScale::FitToScreen),
        (0, 0, 1920, 1080)
    );

    // Percent(400) of 400x250 = 1600x1000 (fits), centred -> (160,40)-(1760,1040).
    assert_eq!(
        pin_update_box(room, (400, 250), PreviewScale::Percent(400)),
        (160, 40, 1760, 1040)
    );

    // Bands kind: pinned_room = work area less caption 30 and transport bar 30 -> (0,30)-(1920,1050).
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
    // 960x540 pin centred at (960,540), bound = Some(960) (its longest side).
    let mut current = (480, 270, 1440, 810);
    let bound = Some(960);

    for scale in [
        PreviewScale::FitToScreenReduced(50),
        PreviewScale::FitToScreenReduced(75),
        PreviewScale::FitToScreen,
    ] {
        // small -> big -> portrait -> square -> low-res -> big: longest side stays 960 at every
        // step because pin_swap_scale maps FitToScreenReduced -> FitToScreen when bound is Some.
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

    // Percent(100) honours own pixels inside the bound: 400x250 stays 400x250 (never upscaled).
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
    // Simulated manual resize box 400x225 with bound Some(400) (longest side).
    pin.content = (760, 427, 1160, 652);
    pin.bound = Some(400);
    pin.transport_bar = false;
    pin.overlay = true;
    pin.caption = pinned_caption_height(96, None);
    pin.restore = None;

    // UntilResized keeps pin.bound (400): 16:9 at FitToScreenReduced(50) -> pin_swap_scale -> FitToScreen
    // -> 400x225 inside the 400x400 room.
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

    // UseScalingSettings passes bound None: room = whole display, FitToScreenReduced(50) -> 960x540.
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

    // maximized = restore.is_some() is kept under UseScalingSettings; bound stays None.
    pin.restore = Some((760, 427, 1160, 652));
    let max_space = pin_swap_space_for(&pin, PinScalingMode::UseScalingSettings);
    assert!(max_space.maximized);
    assert_eq!(max_space.bound, None);
}

/// `box_is_covered` (`src/ui/preview_window/pin_install.rs`): a BoxChange for a scaled/rasterized
/// kind whose held frame already covers the new box owes no decode. Kinds laid out to the box rather
/// than scaled (Text, Archive/Peazip, Audio) are excluded from `box_is_covered`; Archive/Peazip with
/// no text page yet (`text_state: None`) therefore falls through to a BoxChange decode whatever the
/// held frame's size.
///
/// CONTRACT: covered kinds = all animated kinds, StaticImage, Dds, Design, Magick, Pdf, Office, Libre,
/// Calibre, Comic; only BoxChange/Zoom (never TakeUp: CURRENT_MEDIA still holds the file being left);
/// held width/height >= requested. Rasterized pages count as pictures here: the box decides the pixel
/// size they are drawn at, not their content.
///
/// WHY: the band stretches the held frame into the pin's box (`src/ui/preview_window/paint.rs::compose_media_into_band`),
/// so a frame decoded for a bigger box is every pixel a smaller box would be decoded to; decoding the
/// small box would replace it with a thumbnail that later enlargement stretches soft. Asked of the
/// frame (CURRENT_MEDIA), not of any cache, so it holds regardless of later hovers.
///
/// Text and paged Archive/Peazip skip BoxChange for a different reason:
/// `src/ui/preview_window/pointer.rs::relayout_text_for_the_box` re-renders them in place
/// (`relayout_pinned_media` returns None); see `a_page_of_text_answers_its_own_box`.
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

    // Held StaticImage frame 1600x1200 (display-sized box): a 400x300 box change is covered, a
    // 1800x1425 box is not; TakeUp is never covered.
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

    // Every rasterized kind is covered alike, pages included (box_is_covered's scaled-kind list).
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

    // Archive/Peazip (painted-tree listing, text_state None) are laid out to the box, not scaled:
    // excluded from box_is_covered, so BoxChange decodes even with a bigger held frame.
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

/// A Zoom road never decodes an animation, so a wheel notch cannot restart a playing GIF at frame 0.
///
/// `relayout_pinned_media` returns None for animation + Zoom before any decode (Zoom passes resume
/// place 0); the band stretches the held frame into the zoom box (`compose_media_into_band`), so the
/// zoom still renders without re-reading the file.
/// CONTRACT: BoxChange still decodes when the held frame does not cover the new box (it carries the
/// playhead: `keep_animation_place`); TakeUp always decodes (new file, no held frame of it).
/// XREF: `src/ui/preview_window/pin_install.rs::relayout_pinned_media`.
#[test]
fn a_zoom_does_not_begin_a_playing_animation_again() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let held = |kind: MediaType, width: u32, height: u32| {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            // A three-frame run with the playhead on its last frame (file_index 2, in range): a
            // real place `current_frame_of_file()` reads as 2 and a frame whose size
            // `current_width()`/`current_height()` return the frame's own pixels, not the 0/None
            // an out-of-range index on a one-frame run gave. Relayout must not install over the
            // media, so the playhead stays 2.
            let frames = (0..3)
                .map(|file_index| {
                    let mut frame =
                        ImageFrame::new(vec![0u8; (width * height * 4) as usize], width, height, 0);
                    frame.file_index = file_index;
                    Arc::new(frame)
                })
                .collect::<Vec<_>>();
            let mut frame = static_image_media(Arc::clone(&frames[0]), kind);
            frame.frames = frames;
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
        // Zoomed in (800x675 > 400x300 frame) and zoomed back (400x300 < 1600x1200 frame): neither
        // is a decode.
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
        // CURRENT_MEDIA untouched: (media_type, current_frame) still (kind, 2).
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
        // BoxChange (1800x1425 > held frame) and TakeUp are both still owed a decode.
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

/// Text + BoxChange owes no decode: `relayout_text_for_the_box` re-renders the page in place at
/// `first_line`, keeping selection and font scale, so `relayout_pinned_media` returns None.
///
/// WHY: a load here renders from line 0 (`first_line` is not a load input); `keep_text_place` then
/// copies `first_line` onto that frame, so the next scroll jumps from the first-drawn line.
///
/// TakeUp still decodes: the pin is built whole for a new file, and only that load produces the
/// full-mode page with the line-number gutter (`current_text_options().full_mode = pinned()`).
/// XREF: `src/ui/preview_window/pin_install.rs::{relayout_pinned_media, keep_text_place}`, `PinRelayoutRoad`.
#[test]
fn a_page_of_text_answers_its_own_box() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Real 60-line text page loaded full_mode (text_state Some), then first_line = 20: the reader's
    // line the BoxChange skip must not lose.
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

/// `RHP_RESIZE_TRACE` gate (`src/ui/preview_window/pin_resize_probe.rs`): the diagnostic opens a
/// step and writes a trace line only when the env var is present (`ASKED`, read once), or a test
/// overrides the gate on its thread via `stand_the_trace_in`.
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

/// `a_step_line` format: `resize step box {left},{top},{W}x{H} {grew|shrank} paint {cost} host {cost}`.
/// A cost the step did not measure prints as `-`; measured costs print `{:.3}ms`.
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

    // grew=false -> "shrank"; unmeasured paint prints '-' (not 0) while host stays 1.000ms.
    let mut bare = pin_resize_probe::a_step_at((100, 200, 400, 600), false);
    bare.host = took(1);
    let line = pin_resize_probe::a_step_line(&bare);
    assert!(line.contains("shrank"), "{line}");
    assert!(line.contains("paint - host 1.000ms"), "{line}");
}

/// `pin_replaced_box` on display/DPI change: an unmaximized pin keeps its top-left and pixel size,
/// fitted down proportionally only when the new room is smaller (no DPI-ratio rescale); a maximized
/// pin re-runs maximize on the new room (`pin_maximize_decided`, `restore: None`) so its box is the
/// file fitted to the new room, not the old display's box.
#[test]
fn a_pin_put_back_on_another_display_keeps_its_box_and_a_maximized_one_refits_to_the_room() {
    // Media box carried across in the hand's pixels: 600x400 at (2000,200).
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
    // Target room 400x370 cannot hold 600x400: fitted down proportionally (400x267) keeping the
    // top-left; the caller (`replace_pinned_window`) clamps the position afterwards.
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
    // Maximized pin (`restore: Some(..)`): re-maximized on the new room -> 1867x1050 for 16:9,
    // not the hand's 1000x600 standing box.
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

/// `the_pin_owes_a_paint` (`src/ui/preview_window/tick.rs`): a frame already painted by the hand's own
/// message is not repainted by the tick that follows - one resize paint per display frame.
///
/// A resize paints in the pointer message: new box, sampled band and window size in one
/// `UpdateLayeredWindow` (`src/ui/preview_window/pin_geometry.rs::apply_pin_drag`), which bumps
/// `PIN_PAINTS`. For a playing picture the next tick advances a frame and would paint the same window
/// again (two display-sized bands on the thread that also advances the animation).
/// CONTRACT: `needs_repaint && !the_reveal_is_this_paint && PIN_PAINTS == paints_before_the_pump`.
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

/// A BoxChange box already covered by a playing frame's pixels owes no decode, and the frame keeps playing.
///
/// `box_is_covered` includes all five animated kinds, so a smaller box returns None from
/// `relayout_pinned_media`; the band stretches the held frames, preserving the bigger pixels a later
/// enlargement draws from (decoding the small box would leave a thumbnail). A decode would also read
/// the file from frame 0 up to the resume place (`src/ui/preview_window/animated.rs::load_animated_gif`)
/// and land a new run over the playing one.
#[test]
fn a_box_a_playing_frame_already_covers_owes_the_resize_no_decode() {
    let _room = the_room_to_itself();
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Pin at current_frame 1 of a 2-frame 1600x1200 run (display-sized box).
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
        // Box 1800x1425 exceeds the 1600x1200 frames: not covered, so BoxChange decodes.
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

/// A box change lands on the frame carrying the pin's place; the place is `ImageFrame::file_index`
/// (from the file's first frame), not the frame's index among `frames` (a part-way decode or a released
/// run shifts that).
///
/// A BoxChange decode begins at the pin's place (`resume_at`), so its answer holds
/// `ANIMATION_STARTUP_FRAMES` frames from there (`src/ui/preview_window/animated.rs::load_animated_gif`);
/// `keep_animation_place` merges the old run with the answer by `file_index` (`merge_the_run`) and
/// puts `current_frame` on the first frame with `file_index >= wanted`, and carries `last_frame_time`
/// minus the wait already served so the frame is not held one extra delay (a beat shown twice).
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
    // Shape of a streaming loader answer begun at `from`: ANIMATION_STARTUP_FRAMES frames from
    // `from` onward, each carrying its file_index.
    let answered = |width: u32, height: u32, from: usize| {
        (from..from + ANIMATION_STARTUP_FRAMES)
            .map(|file_index| frame(width, height, file_index))
            .collect::<Vec<_>>()
    };
    // Stand a playing run: frames as given, playhead at index `place`, wait already served `served_ms`.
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

    // Send a decode answer and install it over the pin's own file (pinned_path matches), returning
    // where it landed: (current_frame, file place, frame size, elapsed wait).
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

    // Pin at file_index 3 (5-frame run 0..5, current_frame 3) with 40 ms of its frame wait served;
    // the answer begins at file_index 3.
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

    // Pin played on to file_index 4 while the decode (begun at 3, answer holds 3..5) was out: the
    // answer still holds that place.
    play_to((0..5).map(|index| frame(400, 300, index)).collect(), 4, 10);
    let Some((landed, place, _, _)) = install(answered(800, 600, 3)) else {
        panic!("a frame was installed over the pin's own media");
    };
    assert_eq!(
        (landed, place),
        (4, Some(4)),
        "the frame carrying the place the pin reached while the decode was out"
    );

    // Pin at file_index 11 (12-frame run) vs an answer holding 3..5: `take_pin_relayout` holds it
    // (not caught up) rather than installing the answer's first frame and rewinding the picture by
    // the decode's duration.
    play_to(
        (0..12).map(|index| frame(400, 300, index)).collect(),
        11,
        10,
    );
    let (answer, answers) = channel();
    let mut behind = static_image_media(frame(800, 600, 3), MediaType::AnimatedGif);
    behind.frames = answered(800, 600, 3);
    // Decode still streaming: all_frames_loaded false, shared_frames queue empty and finished false
    // (`load_animated_gif`).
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

/// A box change's answer installs only once it holds the place the pin has played to, not when it
/// answers: the decode is begun at the place the box changed and lands ticks later, so its first
/// frame is where the pin *was*; installing it at once rewound the picture by the decode's duration
/// (a loop of a few frames on every box the held frames did not cover).
///
/// Meanwhile the pin shows the held frame stretched into the new box (`compose_media_into_band`).
/// XREF: `src/ui/preview_window/pin_install.rs::take_pin_relayout`.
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

    // Pin at file_index 7 (frames 5..9, current_frame 2) while the decode begun at file_index 5
    // was out.
    let mut playing = static_image_media(frame(5), MediaType::AnimatedGif);
    playing.frames = (5..9).map(frame).collect();
    playing.current_frame = 2;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    let answer_from = |from: usize, to: usize| {
        let (answer, answers) = channel();
        // Decode answer at a bigger box (80x60 > 40x30 held frame), so `take_pin_relayout`'s
        // adds_nothing does not drop it (an answer no bigger than the held frame is dropped).
        let wider = |file_index: usize| {
            let mut frame = ImageFrame::new(vec![0u8; (80 * 60 * 4) as usize], 80, 60, 0);
            frame.file_index = file_index;
            Arc::new(frame)
        };
        let mut decoded = static_image_media(wider(from), MediaType::AnimatedGif);
        decoded.frames = (from..to).map(wider).collect();
        // Startup frames answered, stream still walking: all_frames_loaded false, finished false.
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

    // Short of the place (answer holds 5..7, pin is at 7): held in `relayout.decoded`, not installed.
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

    // Answer now holds the pin's place (frames 5..9): installed on the frame with file_index 7.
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

/// A place is carried exactly from a released run too: `ImageFrame::file_index` is the file place
/// whichever decode made the frame, while the index in `frames` is not (released runs dropped frames
/// from the front and the decoder replays from frame 0; `MediaData::release_played_frames`).
/// XREF: `MediaData::current_frame_of_file`, `src/ui/preview_window/pin_install.rs::keep_animation_place`.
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

    // Pin on file_index 12, frames behind released; run in hand starts at file_index 10, so
    // current_frame = 2 (= 12 - 10). Wait served: 40 ms.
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

    // Answer from file_index 12 (resume place). Installed because all_frames_loaded None is
    // is_fully_loaded; `held_is_short` (released run) bypasses `adds_nothing`.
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

/// A BoxChange whose animation answer is no bigger than the held frame is dropped, not installed.
///
/// Animations decode at `Percent(100)` (`the_scale_a_road_lays_out_at`), so a box past the file's own
/// pixels (maximize, display carry) asks for frames the same size as the held ones. Installing them
/// rewinds playback to the decode's start place and restarts the stream from there -> snap back a few
/// frames plus a stall until the stream reaches the old place. The band stretches the playing frame
/// instead (`compose_media_into_band`).
///
/// GOTCHA: `take_pin_relayout`'s `adds_nothing` drops such an answer only when the held run is long
/// (`!held_is_short`); a stopped-short or released run installs it regardless.
/// XREF: `src/ui/preview_window/pin_install.rs::take_pin_relayout`.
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

    // Pin playing 800x600 frames (its own pixels), current_frame 1 of 3 (file_index 4).
    let mut playing = static_image_media(frame(800, 600, 3), MediaType::AnimatedGif);
    playing.frames = (3..6).map(|index| frame(800, 600, index)).collect();
    playing.current_frame = 1;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // Box-change answer: same 800x600 size, file_index 4..7.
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

/// `carried_pin_box` is move-only: same pixel size, never resized; a box wider or taller than the
/// target work area is refused (`None`), not fitted.
///
/// Placement: the window centre's offset from the source work-area centre applied to the target
/// work-area centre, clamped (slid) inside the target work area. No display on that side -> `None`.
/// XREF: `src/ui/preview_window/pin_geometry.rs::carried_pin_box`.
#[test]
fn a_window_is_carried_to_the_display_beside_it_at_the_size_it_has() {
    let desk = RecordedDisplays::desk_of(&[bounds(), right_of_bounds()], 96);

    // 400x300 centred in display 1 (1000x800 at origin) lands centred in display 2 (1000..2000).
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

    // Offset past the target's edges is clamped (slid), not shrunk: top-left corner maps to
    // top-left corner of display 2.
    assert_eq!(
        carried_pin_box(&desk, (0, 0, 400, 300), PinSide::Right),
        Some((1000, 0, 1400, 300)),
        "a window in the corner of one display arrives in the same corner of the next"
    );

    // 1200 wide > target 1000: refused (None).
    let too_wide = (0, 0, 1200, 300);
    assert_eq!(
        carried_pin_box(&desk, too_wide, PinSide::Right),
        None,
        "a display narrower than the window refuses the move rather than fitting it"
    );

    // Single-display desk: no display on that side -> None.
    let one_display = RecordedDisplays::one_display(bounds(), 96);
    assert_eq!(
        carried_pin_box(&one_display, centred, PinSide::Right),
        None,
        "there is no display on the right of the only one there is"
    );
}

/// `pin_restore_box` contract: a changed box (`dragged_from != dragged_to`) drops `restore`; only an
/// unchanged box keeps it (hand move/resize, `centre_pinned_window`).
///
/// GOTCHA: production carry of a MAXIMIZED pin does not go through this path: it re-maximizes on the
/// target display and keeps a translated restore (`carry_pinned_window_to_the_display_beside_with`;
/// proved by `a_maximized_pin_carried_to_the_display_beside_re_maximizes_and_translates_restore`).
/// This test only pins `pin_restore_box`'s drop rule via `carried_pin_box`.
/// XREF: `src/ui/preview_window/pin_geometry.rs::pin_restore_box`.
#[test]
fn a_maximized_pin_carried_to_another_display_drops_its_restore_box() {
    let desk = RecordedDisplays::desk_of(&[bounds(), right_of_bounds()], 96);
    let maximized = (0, 0, 920, 740);
    let put_aside = Some((200, 100, 600, 700));

    let carried = carried_pin_box(&desk, maximized, PinSide::Right)
        .expect("the second display has room for the box the maximize arranged");

    assert_eq!(
        pin_restore_box(put_aside, maximized, carried),
        None,
        "the carried box differs from the one the pin was maximized from, so the restore the \
         maximize held is dropped"
    );
}

/// `translate_restore_rect` contract: width, height and centre offset scale by `to_dpi / from_dpi`
/// only when both DPIs are nonzero and differ (i64 truncating); dims clamp to the target room and the
/// result clamps inside the target work area.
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

    // Same DPI 96 -> 96: 400x400 size kept; centre offset (400-960, 300-540) = (-560,-240) applied to
    // target centre (2880,540) -> (2120,100)-(2520,500).
    let translated = translate_restore_rect(prev, from, to, 96, 96);
    assert_eq!(translated, (2120, 100, 2520, 500));

    // 96 -> 144 (1.5x): width/height and centre offset scale by 1.5 -> 600x600.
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

/// Guard for the standing pin: holds the pin `take_pin_for_a_test` removed and puts it back on
/// drop (`stand_pin`, panic-safe), so a failing assertion here can never leave this test's pin in
/// another test's `PIN_STATE` (`src/ui/preview_window/pin_window.rs::stand_pin`).
struct PutBack(Option<PinnedPreview>);

impl Drop for PutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// Guard for `CURRENT_MEDIA`: takes the media the test found (`None` when the previous test left
/// the slot empty) and puts it back on drop (panic-safe), so the loading media this test installs
/// (`create_loading_media`, stamped `loading_start: Some`) can never leak into another test's
/// frame or its `pin_awaits_its_first_frame` hold (`src/ui/preview_window/pin_lifecycle.rs`).
struct CurrentMediaPutBack(Option<MediaData>);

impl CurrentMediaPutBack {
    fn take() -> Self {
        Self(CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take()))
    }
}

impl Drop for CurrentMediaPutBack {
    fn drop(&mut self) {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            *media = self.0.take();
        }
    }
}

/// Maximized carry (`carry_pinned_window_to_the_display_beside_with` maximized branch): refits the
/// file to the target room via `pin_maximize_decided(restore: None)`, translates `restore` with
/// `translate_restore_rect`, KEEPS `restore` Some (still maximized), and requests `PinBox(new_content)`.
///
/// Takes the room (`the_room_to_itself`) and saves/restores `PIN_STATE` and `CURRENT_MEDIA` on
/// drop: this test writes both process-wide slots, and an unguarded run clobbered concurrent
/// room-holding tests or leaked its 800x600 loading media into the next ones
/// (`bf3-d` #4/#5/#7/#8).
#[test]
fn a_maximized_pin_carried_to_the_display_beside_re_maximizes_and_translates_restore() {
    let _room = the_room_to_itself();
    let _pin_put_back = PutBack(take_pin_for_a_test());
    let _media_put_back = CurrentMediaPutBack::take();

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
}

/// Second test display: same 1000x800 room as `bounds()`, immediately to its right (1000..2000).
fn right_of_bounds() -> ScreenBounds {
    let first = bounds();

    ScreenBounds {
        left: first.right,
        top: first.top,
        right: first.right + (first.right - first.left),
        bottom: first.bottom,
    }
}

/// An installed answer's run keeps streaming: the relayout's `cancel` arc is taken before the
/// relayout is dropped, because `pin_media_load` hands the same Arc to the decode thread and to the
/// installed media as `stream_cancel` (`PinRelayout::cancel`, `take_pin_relayout`).
///
/// GOTCHA: a `cancel` left in `PinRelayout` at drop sets the flag on the just-installed media, so its
/// stream stops at once: the run keeps only its startup frames (file head absent ->
/// `frame_of_file_start` None) and `advance_frame` holds its last frame instead of wrapping.
/// XREF: `src/ui/preview_window/pin_install.rs::{take_pin_relayout, pin_media_load}`.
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

    // Pin part-way through its file: 400x300 frames 40..42, current_frame 0 (file_index 40).
    let mut playing = static_image_media(frame(400, 300, 40), MediaType::AnimatedGif);
    playing.frames = (40..42).map(|index| frame(400, 300, index)).collect();
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // Answer plus the same cancel arc on both the relayout and media.stream_cancel (as
    // `pin_media_load` wires them). Bigger box (800x600 > 400x300 held frame), so it is installed
    // rather than dropped by `adds_nothing`.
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

/// A place a hand names after a resize (track click -> `show_the_frame_of`) is a place the run still holds.
///
/// A BoxChange decode answers only `ANIMATION_STARTUP_FRAMES` (2) frames from the resume place; taken
/// as the whole run, every other file place would be unreachable and a track click would land on the
/// nearest frame of a thumbnail of the file's middle. `keep_animation_place` keeps the old run around
/// the answer and the answer's frames take the places they name by `file_index`.
/// XREF: `src/ui/preview_window/pin_install.rs::keep_animation_place`, `MediaData::sync_shared_frames`.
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

    // Full 300-frame run (file_index 0..300) with playhead at file_index 140.
    let mut playing = static_image_media(frame(400, 300, 0), MediaType::AnimatedGif);
    playing.frames = (0..300).map(|index| frame(400, 300, index)).collect();
    playing.current_frame = 140;
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = Some(playing);
    }

    // Box-change answer: 2 frames from file_index 140 at the new 800x600 box.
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

    // Every file place is held: show_the_frame_of lands exactly, at the held frame's own size
    // (400x300 old frames, 800x600 answer frames).
    let place = |target: usize| {
        // CALL `show_the_frame_of` BEFORE locking CURRENT_MEDIA: it takes that lock itself, and
        // std::sync::Mutex is not reentrant.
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

/// Frames the still-running stream lands after a resize take the place they name in the run instead of
/// being pushed beside an existing frame: `MediaData::sync_shared_frames` matches by `file_index` and
/// replaces in place on an unreleased run, so the run keeps one frame per file place and the playhead
/// stays on its place.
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

/// `the_scale_a_road_lays_out_at` (`src/ui/preview_window/pin_install.rs`): all five animated kinds
/// decode at `Percent(100)` on EVERY road (TakeUp, BoxChange, Zoom); every other kind uses
/// `FitToScreen` for TakeUp/BoxChange and `Percent(100)` for Zoom.
///
/// WHY: a maximized animation on a large display otherwise asks the decoder for millions of invented
/// pixels per frame, which cannot keep up with the authored delay (slow motion); the band stretches
/// the held frames instead (`compose_media_into_band`).
///
/// Only app-decoded frame streams are in scope: Video/EngineSvg/EngineFont are host/player drawn
/// (relayout returns None before decoding) and still answer FitToScreen for BoxChange.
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

    // Video and the two WebView2-drawn kinds are host/player placed (relayout returns None before
    // decoding), so the pure fn's FitToScreen answer is unused in production.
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

    // Zoom -> Percent(100) for every laid-out kind; BoxChange matches that only for animations.
    for kind in laid_out_for_the_box {
        assert_eq!(
            the_scale_a_road_lays_out_at(PinRelayoutRoad::Zoom, Some(kind)),
            PreviewScale::Percent(100),
            "a wheel past the window lays {kind:?} out for its own pixels"
        );
    }

    // kind None (no media on screen yet): FitToScreen for both TakeUp and BoxChange.
    for road in [PinRelayoutRoad::TakeUp, PinRelayoutRoad::BoxChange] {
        assert_eq!(
            the_scale_a_road_lays_out_at(road, None),
            PreviewScale::FitToScreen,
            "a pin with no media yet is laid out for the room rather than for pixels nothing has"
        );
    }
}
