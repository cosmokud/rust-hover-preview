use super::*;

/// Fresh temp folder holding only `a.png`, `b.png`, `c.png` (8 bytes each), cleared first.
/// CONTRACT: fresh temp folder has no cached view sort, so `pin_navigation::order` walks it
/// in natural name order `a.png, b.png, c.png`.
/// XREF: `src/ui/preview_window/pin_navigation.rs::order`.
fn walkable_folder(name: &str) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-pin-walk-tests")
        .join(name);
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");

    for picture in ["a.png", "b.png", "c.png"] {
        std::fs::write(folder.join(picture), vec![0u8; 8]).expect("a file a test can write");
    }

    folder
}

/// RAII guard setting `CONFIG.pin_nav_{video,audio,others} = All` for a test, restoring the
/// previous triplet on drop (`pin_nav_image` untouched; poisoned lock skips restore).
/// GOTCHA: global `CONFIG`; parallel tests observe `All` while the guard is held.
struct WalkEveryFile(PinNavFileTypes, PinNavFileTypes, PinNavFileTypes);

impl WalkEveryFile {
    fn set() -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = (
            config.pin_nav_video,
            config.pin_nav_audio,
            config.pin_nav_others,
        );
        config.pin_nav_video = PinNavFileTypes::All;
        config.pin_nav_audio = PinNavFileTypes::All;
        config.pin_nav_others = PinNavFileTypes::All;

        WalkEveryFile(was.0, was.1, was.2)
    }
}

impl Drop for WalkEveryFile {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_nav_video = self.0;
            config.pin_nav_audio = self.1;
            config.pin_nav_others = self.2;
        }
    }
}

/// `PinStep::step` walks the handed `order` and wraps at both ends: forward past the last
/// file lands on the first; `direction = -1` wraps back from the head to the last.
#[test]
fn a_walk_steps_through_the_playlist_and_round_again() {
    let _every_file = WalkEveryFile::set();
    let folder = walkable_folder("bounded");
    let list = vec![
        folder.join("a.png"),
        folder.join("b.png"),
        folder.join("c.png"),
    ];

    let mut walk = PinStep {
        at: list[0].clone(),
        from: list[0].clone(),
        direction: 1,
        to_the_end: None,
        // Playlist snapshot from the planner answer (`PinStep::order`); `step` reads it
        // without touching disk or `CONFIG`.
        order: list.clone(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: None,
    };

    assert_eq!(
        walk.step(),
        Some(list[1].clone()),
        "the walk steps through the playlist it was handed"
    );
    assert_eq!(walk.step(), Some(list[2].clone()));
    assert_eq!(
        walk.step(),
        Some(list[0].clone()),
        "and round again past the end rather than ending: a folder is a ring"
    );
    assert_eq!(
        walk.at, list[0],
        "the walk stands on the file it last landed on, which is where the next step is \
             taken from rather than from the file the pin is still showing"
    );

    // Backward step: previous file in the same order, wrapped at the head.
    walk.direction = -1;
    assert_eq!(
        walk.step(),
        Some(list[2].clone()),
        "a step back is the previous file of the order, wrapped at the start"
    );
}

/// `pin_step_off` advances past an unshowable file (`a.png -> b.png`), drops the walk once
/// `step_over` is exhausted, and queues nothing when the failed pick had no walk.
#[test]
fn stepping_over_a_file_the_pin_cannot_show_carries_the_walk_on() {
    let _every_file = WalkEveryFile::set();
    let folder = walkable_folder("carried-on");

    let mut held: Option<PinStep> = None;
    let walk = PinStep {
        at: folder.join("a.png"),
        from: folder.join("a.png"),
        direction: 1,
        to_the_end: None,
        order: vec![folder.join("a.png"), folder.join("b.png")],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: None,
    };

    pin_step_off(Some(walk), &mut held);

    let walk = held
        .clone()
        .expect("the walk is handed back rather than spent");
    assert_eq!(
        walk.at,
        folder.join("b.png"),
        "standing on the next file, which is the one the walk carries on to"
    );

    // Exhausted walk (`missed >= order.len() - 1`): `step_over` returns None, `held` stays
    // None so the caller shows the failure mark (`show_pin_failure`) instead of looping.
    let mut spent: Option<PinStep> = None;
    pin_step_off(Some(walk), &mut spent);
    assert!(
        spent.is_none(),
        "the walk that has run out of files is not held, so nothing is asked for again"
    );

    // No walk (a failed listing pick, `refuse_pinned_media`): `pin_step_off` queues nothing;
    // caller shows the failure mark (`src/ui/preview_window/pin_walk.rs::show_pin_failure`).
    let mut none_left: Option<PinStep> = None;
    pin_step_off(None, &mut none_left);
    assert!(
        none_left.is_none(),
        "a failure with no walk under it queues nothing: navigation moves forward only, so a \
             folder with one broken file in it can be walked past with Next"
    );
}

/// A failed file with no next step stays open as the `Unplayable` failure mark:
/// `paint_failure_mark` draws an opaque cross of panel + ink; the `unplayable_media` frame at
/// `(PIN_FAILURE_SIDE, PIN_FAILURE_SIDE)` is a square `pin_media_is_alive(false)` reports
/// alive and `pin_media_failed_before_a_frame(None)` ignores; `show_pin_failure` queues it answered.
#[test]
fn a_failed_file_with_nowhere_to_step_to_is_left_standing_as_the_mark() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let broken = PathBuf::from("C:\\folder\\broken.mp4");
    let mut pin = overlay_pin((0, 0, 320, 240), PinChrome::always());
    pin.path = broken.clone();
    stand_pin(Some(pin));

    // Explicit palette (not `ChromePalette::current()`): proves `paint_failure_mark` writes
    // the cross itself; a blank frame would still pass the liveness check below.
    let palette = pin_chrome::ChromePalette {
        background: [10, 20, 30],
        foreground: [240, 240, 240],
        accent: [0, 0, 0],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let mut pixels = vec![0u8; 128 * 128 * 4];
    pin_chrome::paint_failure_mark(&mut pixels, 128, 128, &palette);

    assert_eq!(
        pixels.len(),
        128 * 128 * 4,
        "a 128 by 128 mark is a whole bitmap and not a quarter of one"
    );
    assert!(
        pixels.chunks(4).all(|pixel| pixel[3] == 255),
        "every pixel of it is written, so it is a surface the pin's own compositor may copy \
             rather than blend, and the tray's backdrop is never seen through it"
    );
    let panel = [30u8, 20, 10, 255];
    let ink = [240u8, 240, 240, 255];
    let painted = pixels.chunks(4).filter(|pixel| **pixel == ink).count();
    assert!(
        painted > 0 && painted < pixels.len() / 4,
        "and something is drawn on the panel in the theme's ink: a cross fills part of it \
             rather than all of it, and a flat panel says nothing at all about the file that \
             failed"
    );
    // Cross edge = `put` blends `foreground` over `background` only, so every pixel is panel,
    // ink, or a mix of both; no other palette colour or transparent backdrop enters.
    // XREF: `src/text/pin_chrome/primitives.rs::draw_cross`.
    let between = |pixel: &[u8]| {
        (0..3).all(|channel| {
            let (low, high) = (
                panel[channel].min(ink[channel]),
                panel[channel].max(ink[channel]),
            );
            (low..=high).contains(&pixel[channel])
        })
    };
    assert!(
        pixels
            .chunks(4)
            .all(|pixel| *pixel == panel || *pixel == ink || between(pixel)),
        "and the two of them, and what the two mix to where the cross ends, are the only colours \
         in it"
    );
    // Both diagonal strokes present: exact-ink count >= 8 on row 64 (crossing) and on rows
    // 32 and 96 (arms reaching toward the corners).
    let row = |y: usize| {
        pixels
            .chunks(4)
            .skip(y * 128)
            .take(128)
            .filter(|pixel| **pixel == ink)
            .count()
    };
    assert!(
        row(64) >= 8,
        "the middle of the mark is where the strokes cross"
    );
    assert!(
        row(32) >= 8 && row(96) >= 8,
        "and the strokes reach out towards all four corners of the panel, which is what says \
             *could not be shown* rather than *empty*"
    );

    // `unplayable_media` builds a `PIN_FAILURE_SIDE` square without measuring the failed file.
    let media = unplayable_media((PIN_FAILURE_SIDE, PIN_FAILURE_SIDE));
    assert_eq!(
        (media.current_width(), media.current_height()),
        (PIN_FAILURE_SIDE, PIN_FAILURE_SIDE),
        "the mark is the shape the pin is given, so installing it never depends on measuring \
             a file whose measurement is what cannot be trusted"
    );

    // `Unplayable` is app-held: `pin_media_is_alive(false)` returns true (explicit arm), so
    // a pin showing only the mark stays open instead of closing as a dead source.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    assert!(
        pin_media_is_alive(false),
        "a window with the mark in it is a window with something in it: a file that fails and \
             has nowhere to step to is shown, not closed"
    );

    // Liveness is per `MediaType`, not pixel content: `pin_media_failed_before_a_frame(None)`
    // returns None for `Unplayable` (only NativeVideo/Video can fail before a frame), so the
    // mark is never stepped over or re-marked by the player-failure path.
    assert!(
        pin_media_failed_before_a_frame(None).is_none(),
        "and the mark is not a failure a second time, so it is not stepped over or re-marked \
             for ever"
    );

    // `show_pin_failure` queues an already-answered `PinLoad` (`PinLoad::answered`):
    // `take_pin_load` returns `Some` immediately, with no worker or decode behind the mark.
    let mut load: Option<PinLoad> = None;
    assert!(
        show_pin_failure(&broken, &mut load),
        "a pin that is up is given the mark"
    );
    let answer =
        take_pin_load(&mut load).expect("the mark's load is answered before it is handed over");
    assert_eq!(
        answer.path, broken,
        "for the file that failed, and not for any other"
    );
    assert!(
        answer.walk.is_none(),
        "and it is not a step of a walk, there being none to step"
    );
    let answer = answer.media.expect("a mark is always a frame");
    assert_eq!(
        answer.media_type,
        MediaType::Unplayable,
        "of the kind that reads as alive"
    );
    assert!(
        !answer.is_streaming(),
        "and it is not something still being decoded: a cross this app drew is not queued"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Fresh temp folder with `a.mp3`, `b.mp3`, `c.mp3` plus `a.png`, `b.png` (cleared first).
/// CONTRACT: mp3 claims under `[audio]` (`src/formats/lists/list_store.rs::AUDIO`), so a
/// shuffled Audio walk picks only the mp3s while pngs exercise "not a sound" filtering;
/// fresh folder -> no cached view sort -> natural name order.
fn sounded_folder(name: &str) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-pin-walk-tests")
        .join(name);
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");

    for sound in ["a.mp3", "b.mp3", "c.mp3"] {
        std::fs::write(folder.join(sound), vec![0u8; 8]).expect("a file a test can write");
    }
    for picture in ["a.png", "b.png"] {
        std::fs::write(folder.join(picture), vec![0u8; 8]).expect("a file a test can write");
    }

    folder
}

/// Shuffled `PinJob::Walk` answer: `walk.shuffle` true, `order[0]` is the pinned file, and
/// `order[1..]` is every other `[audio]` file of the folder; the first `step()` lands on a
/// sound that is not the pinned file.
#[test]
fn a_shuffled_playlist_starts_on_the_pinned_file_and_holds_every_sound() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-pick");
    let sounds = [
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let pinned = folder.join("b.mp3");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;

    let answer = answer_pin_job(&PinJob::Walk {
        at: pinned.clone(),
        step: 1,
        anchor: None,
        config: Box::new(config),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(mut walk)) = answer else {
        panic!("a walk is always answered");
    };

    assert!(
        walk.shuffle,
        "the walk shuffles when the pin's shuffle is on"
    );
    assert_eq!(
        walk.order.first(),
        Some(&pinned),
        "the playlist starts on the file the pin is showing"
    );
    let mut rest = walk.order[1..].to_vec();
    rest.sort();
    let mut expected: Vec<PathBuf> = sounds
        .iter()
        .filter(|sound| *sound != &pinned)
        .cloned()
        .collect();
    expected.sort();
    assert_eq!(
        rest, expected,
        "and holds every other sound of the folder after it, in an order of its own"
    );

    // First step lands on `order[1]`: a folder sound, never the pinned file.
    let landed = walk
        .step()
        .expect("a playlist of three has one to step onto");
    assert!(
        sounds.contains(&landed),
        "a shuffled step lands on a sound of the folder: {landed:?}"
    );
    assert_ne!(landed, pinned, "and never on the file the pin is showing");
}

/// Single-file shuffled playlist: `PinStep::step` returns None (shuffle rejects a self-step);
/// an empty `order` also returns None.
#[test]
fn a_playlist_of_only_the_pinned_file_has_nowhere_to_shuffle() {
    let folder = sounded_folder("shuffle-alone");
    let only = folder.join("only.mp3");

    let mut walk = PinStep {
        at: only.clone(),
        from: only.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![only.clone()],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: None,
    };
    assert!(
        walk.step().is_none(),
        "the one sound of the playlist is the one on screen: a respawn of nothing is \
             nowhere to go"
    );

    walk.order = Vec::new();
    assert!(
        walk.step().is_none(),
        "and a playlist of nothing at all is the same answer"
    );
}

/// `PinStep::jump` targets the ends, not neighbours: `jump(true)` -> last file, `jump(false)`
/// -> first; returns None when already there or `order` is empty; never wraps.
#[test]
fn a_jump_puts_the_walk_on_the_first_file_or_the_last() {
    let folder = sounded_folder("jump-ends");
    let list = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];

    let mut walk = PinStep {
        at: list[1].clone(),
        from: list[1].clone(),
        direction: 1,
        to_the_end: Some(true),
        order: list.clone(),
        missed: 0,
        shuffle: false,
        progress: 1,
        anchor: None,
    };

    assert_eq!(
        walk.jump(true),
        Some(list[2].clone()),
        "the end of the playlist is its last file, whether or not the walk wraps"
    );
    assert_eq!(
        walk.jump(false),
        Some(list[0].clone()),
        "and its beginning is the first one, which a back step from the head would not reach"
    );
    assert_eq!(
        walk.jump(false),
        None,
        "a press on the file the walk already stands on moves nothing"
    );
    assert_eq!(
        walk.jump(true),
        Some(list[2].clone()),
        "and the same the other way, from the head of the order"
    );

    walk.order = Vec::new();
    assert!(
        walk.jump(false).is_none(),
        "a playlist of nothing has no beginning to be put on"
    );
}

/// Shuffled Audio walk from `answer_pin_job` (`pin_nav_audio = Category`): `order` holds the
/// pinned file first plus only the folder's `[audio]` files (`lists::AUDIO`); with
/// `pin_mode_audio_shuffle = false` the same job returns the folder's name order.
#[test]
fn a_walk_that_shuffles_carries_the_sounds_of_the_folder() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("planner-shuffle");
    // Test-local config copy passed in `PinJob::Walk.config`; app `CONFIG` untouched.
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;

    let answer = answer_pin_job(&PinJob::Walk {
        at: folder.join("b.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = answer else {
        panic!("a walk is always answered");
    };

    assert!(
        walk.shuffle,
        "the walk shuffles when the pin's shuffle is on"
    );
    let mut rest = walk.order[1..].to_vec();
    rest.sort();
    assert_eq!(
        walk.order.first(),
        Some(&folder.join("b.mp3")),
        "the playlist starts on the file the pin is showing"
    );
    assert_eq!(
        rest,
        vec![folder.join("a.mp3"), folder.join("c.mp3")],
        "and holds the folder's `[audio]` files after it, and no file of another kind"
    );

    // Shuffle off: linear `order` is the folder list as-is.
    config.pin_mode_audio_shuffle = false;
    let answer = answer_pin_job(&PinJob::Walk {
        at: folder.join("b.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = answer else {
        panic!("a walk is always answered");
    };
    assert!(
        !walk.shuffle,
        "and the walk does not shuffle with the shuffle off"
    );
    assert_eq!(
        walk.order,
        vec![
            folder.join("a.mp3"),
            folder.join("b.mp3"),
            folder.join("c.mp3"),
        ],
        "a walk that steps to the file beside it walks the folder's own order"
    );
}

/// `Home`/`End` jump: `PinJob::Walk { step: 0, to_the_end: Some(bool) }` puts the walk on
/// the first (`false`, `direction = -1`) or last (`true`, `direction = 1`) file without
/// stepping from the pinned file.
/// XREF: `src/ui/preview_window/pin_walk.rs::PinStep::jump`.
#[test]
fn a_planner_answer_puts_the_walk_on_the_end_the_press_asked_for() {
    let _every_file = WalkEveryFile::set();
    let folder = walkable_folder("jump-ended");

    for (to_the_end, expected) in [(false, "a.png"), (true, "c.png")] {
        let answer = answer_pin_job(&PinJob::Walk {
            at: folder.join("b.png"),
            step: 0,
            to_the_end: Some(to_the_end),
            anchor: None,
            config: Box::new(CONFIG.lock().expect("the configuration").clone()),
            session: None,
        });
        let Some(PinPlanned::Walk(walk)) = answer else {
            panic!("a walk is always answered");
        };

        assert_eq!(
            walk.at,
            folder.join(expected),
            "the walk is put on the folder's {} file",
            if to_the_end { "last" } else { "first" }
        );
        assert_eq!(
            walk.direction,
            if to_the_end { 1 } else { -1 },
            "and it steps on the way the press was pointing"
        );
    }
}

/// Shuffled Images walk (`pin_mode_image_shuffle = true`, `pin_nav_image` at its default
/// `Category`): `order` is `b.png` first plus only the folder's `[image]` files
/// (`lists::IMAGE`); with shuffle off the walk uses the folder's own list.
/// XREF: `Preview Settings → Image → Pin Mode → Shuffle`;
/// `src/ui/preview_window/pin_walk.rs::answer_pin_job`.
#[test]
fn a_walk_that_shuffles_carries_the_pictures_of_the_folder() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("planner-shuffle-pictures");
    // Test-local config copy passed to the planner; app `CONFIG` untouched.
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_mode_image_shuffle = true;

    let answer = answer_pin_job(&PinJob::Walk {
        at: folder.join("b.png"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = answer else {
        panic!("a walk is always answered");
    };

    assert!(
        walk.shuffle,
        "the walk shuffles when the picture's shuffle is on"
    );
    assert_eq!(
        walk.order.first(),
        Some(&folder.join("b.png")),
        "the playlist starts on the file the pin is showing"
    );
    let mut rest = walk.order[1..].to_vec();
    rest.sort();
    assert_eq!(
        rest,
        vec![folder.join("a.png")],
        "and holds the folder's `[image]` files after it, and no file of another kind"
    );

    // Shuffle off: linear folder order (contains `a.png`).
    config.pin_mode_image_shuffle = false;
    let answer = answer_pin_job(&PinJob::Walk {
        at: folder.join("b.png"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = answer else {
        panic!("a walk is always answered");
    };
    assert!(
        !walk.shuffle,
        "and the walk does not shuffle with the shuffle off"
    );
    assert!(
        walk.order.contains(&folder.join("a.png")),
        "a walk that steps to the file beside it walks the folder's own order: {:?}",
        walk.order
    );
}

/// `MediaType::Unplayable` is a full frame kind: bubble picture yes, no preview gate
/// (`kind() == None`), `PinFrame::Shaped`, and no transport bar (`pin_transport_kind` false).
#[test]
fn the_mark_is_drawn_wherever_a_frame_is() {
    assert!(
        MediaType::Unplayable.has_bubble_picture(),
        "a bubble collapsed over a file that failed shows the failure, not a mark standing in \
             for a picture that is not there"
    );
    assert_eq!(
        MediaType::Unplayable.kind(),
        None,
        "and it is behind no preview gate: a window already standing over a file it could \
             not draw does not become hideable the moment the user hides films"
    );
    assert_eq!(
        pin_frame(Some(MediaType::Unplayable), true),
        PinFrame::Shaped,
        "a square of its own is a shape a window scales both sides of"
    );
    assert!(
        !pin_transport_kind(Some(MediaType::Unplayable)),
        "and there is nothing playing behind it, so there is no bar to carry a playhead"
    );
}

/// `pin_media_is_alive(true)` short-circuits to true for every `MediaType` (advance in
/// flight: the incoming file answers for the pin). Without it (`false`), `EngineSvg`,
/// `EngineFont`, `Video`, and `NativeVideo` answer false with no engine or player running;
/// every other kind (including `Unplayable`) answers true either way.
#[test]
fn a_pin_being_shown_another_file_is_alive_whatever_is_on_screen() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    let mut pin = overlay_pin((0, 0, 80, 60), PinChrome::always());
    pin.path = PathBuf::from("C:\\folder\\whatever.mp4");
    stand_pin(Some(pin));

    for media_type in [
        MediaType::StaticImage,
        MediaType::Dds,
        MediaType::EngineSvg,
        MediaType::EngineFont,
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
        MediaType::Video,
        MediaType::NativeVideo,
        MediaType::Audio,
        MediaType::Pdf,
        MediaType::Text,
        MediaType::Archive,
        MediaType::Peazip,
        MediaType::Office,
        MediaType::Design,
        MediaType::Vector,
        MediaType::Libre,
        MediaType::Magick,
        MediaType::Calibre,
        MediaType::Comic,
        MediaType::Unplayable,
        MediaType::Loading,
    ] {
        let mut media = create_loading_media(8, 8);
        media.media_type = media_type;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }

        assert!(
            pin_media_is_alive(true),
            "{media_type:?} with a next file already in hand is a pin with something to be a \
                 window onto, whatever is behind it right now"
        );
    }

    // Control: the same four kinds with `navigating = false` report gone, proving the true
    // above came from the short-circuit and not the kind.
    for media_type in [
        MediaType::EngineSvg,
        MediaType::EngineFont,
        MediaType::Video,
        MediaType::NativeVideo,
    ] {
        let mut media = create_loading_media(8, 8);
        media.media_type = media_type;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }

        assert!(
            !pin_media_is_alive(false),
            "{media_type:?} with nothing queued and no player or engine behind it really has \
                 come apart: the answer above is the short-circuit and not the kind"
        );
    }

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

#[test]
fn a_pin_wait_puts_its_arc_up_only_once_it_has_outlasted_the_delay() {
    let mut load = PinLoad {
        path: PathBuf::from("C:\\wait\\slow.png"),
        update: PinUpdate {
            content: (0, 0, 100, 100),
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            volume: 50,
        },
        arc: PinArc {
            started: Instant::now(),
            spinner_delay: Duration::from_millis(DEFAULT_SPINNER_DELAY_MS),
            turned: None,
        },
        answer: channel().1,
        walk: None,
        cancel: None,
    };

    assert!(
        !load.arc.due(),
        "a wait that has not run its delay shows no arc"
    );

    load.arc.started = Instant::now() - Duration::from_millis(DEFAULT_SPINNER_DELAY_MS + 1);
    assert!(load.arc.due(), "and a wait that has outlasted it shows one");

    load.arc.spun();
    assert!(
        !load.arc.due(),
        "the turn is a cadence away from the last one rather than due at once, so the \
             moment the delay runs out is one paint and not one paint a tick"
    );
    assert!(
        load.arc.turned.is_some(),
        "and a wait that has had its arc is a wait that does not ask for a second one"
    );

    load.arc.turned = Some(Instant::now() - Duration::from_millis(u64::from(SPINNER_TURN_MS) + 1));
    assert!(
        load.arc.due(),
        "until the spinner's own cadence has come round again"
    );
}

/// `PinLoadCancel` contract: dropping an unanswered `PinLoad` sets the decode stop flag;
/// `take_pin_load` disarms the guard instead of setting it because the answer's media owns
/// that same flag as `stream_cancel` — setting it would stop the just-decoded stream.
/// XREF: `src/ui/preview_window/pin_install.rs::PinLoadCancel`, `::PinRelayout`.
#[test]
fn a_pin_wait_stops_its_decode_unless_the_answer_is_handed_on() {
    let update = || PinUpdate {
        content: (0, 0, 100, 100),
        dpi: 96,
        screen_height: TEST_SCREEN_HEIGHT,
        volume: 50,
    };
    let arc = || PinArc {
        started: Instant::now(),
        spinner_delay: Duration::from_millis(DEFAULT_SPINNER_DELAY_MS),
        turned: None,
    };

    // Dropped unanswered (pin closed mid-load or superseded): guard sets the stop flag.
    let abandoned = Arc::new(AtomicBool::new(false));
    let load = PinLoad {
        path: PathBuf::from("a-file-nothing-is-waiting-for.png"),
        update: update(),
        arc: arc(),
        answer: channel().1,
        walk: None,
        cancel: Some(PinLoadCancel::new(Arc::clone(&abandoned))),
    };
    drop(load);
    assert!(
        abandoned.load(Ordering::Acquire),
        "the file is told to stop decoding rather than left for a window that has gone"
    );

    // Answer taken up: guard disarmed, stop flag stays false for the installed media.
    let handed_on = Arc::new(AtomicBool::new(false));
    let (answer, answers) = channel();
    answer
        .send(Some(static_image_media(
            Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)),
            MediaType::StaticImage,
        )))
        .ok();
    let mut load = Some(PinLoad {
        path: PathBuf::from("a-file-that-answered.png"),
        update: update(),
        arc: arc(),
        answer: answers,
        walk: None,
        cancel: Some(PinLoadCancel::new(Arc::clone(&handed_on))),
    });
    assert!(take_pin_load(&mut load).is_some(), "the answer is taken up");
    assert!(
        !handed_on.load(Ordering::Acquire),
        "without stopping the stream the answer's own media holds"
    );
}

/// `PinWait` is a `PinArc` alias: a walk wait uses the same `spinner_delay` and
/// `SPINNER_TURN_MS` cadence as a media load wait (folder reads run off-thread via the planner).
#[test]
fn a_walk_wait_is_answered_on_the_same_terms_a_load_is() {
    let mut wait = PinWait {
        started: Instant::now(),
        spinner_delay: Duration::from_millis(DEFAULT_SPINNER_DELAY_MS),
        turned: None,
    };

    assert!(
        !wait.due(),
        "a folder that reads inside the delay shows no arc at all"
    );

    wait.started = Instant::now() - Duration::from_millis(DEFAULT_SPINNER_DELAY_MS + 1);
    assert!(wait.due(), "and a read that outlasts it shows one");

    wait.spun();
    assert!(
        !wait.due(),
        "and the turn is a cadence away from the last rather than due at once, so a \
             long folder read does not repaint the window as fast as the loop runs"
    );
}

/// `PinStep::step` walks the handed `order` with no folder re-read; `from()` stays the ask
/// file after stepping (late-answer matching); a wrapped step lands back on the head.
#[test]
fn a_walk_the_planner_answers_carries_the_list_it_walked() {
    let folder = walkable_folder("planner-walked");
    let list = vec![folder.join("a.png"), folder.join("b.png")];

    let mut walk = PinStep {
        at: list[0].clone(),
        from: list[0].clone(),
        direction: 1,
        to_the_end: None,
        order: list.clone(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: None,
    };

    assert_eq!(
        walk.step(),
        Some(list[1].clone()),
        "the walk steps through the playlist it was handed, with no second read of the folder"
    );
    assert_eq!(
        walk.from(),
        list[0],
        "and it still says which file it was asked from after it has moved on, which is \
             what a late answer is matched against"
    );
    assert_eq!(
        walk.step(),
        Some(list[0].clone()),
        "and round again past the end: a folder is a ring, so nothing further is asked of \
             the planner for this walk"
    );
}

/// `shell_format` lowercases extensions as `.ext` (`.png`) and uses the lowercased whole
/// name when absent (`.gitignore`, `license`); `default_app_name` caches per that key, so
/// extensionless files get distinct keys instead of one shared empty format.
#[test]
fn the_shell_is_asked_once_per_format_and_a_dot_file_is_its_own() {
    assert_eq!(shell_format(Path::new("C:\\a\\b.PNG")), ".png");
    assert_eq!(shell_format(Path::new("C:\\a\\b.png")), ".png");
    assert_eq!(shell_format(Path::new("C:\\a\\.gitignore")), ".gitignore");
    assert_eq!(shell_format(Path::new("C:\\a\\LICENSE")), "license");

    assert_ne!(
        shell_format(Path::new("C:\\a\\.gitignore")),
        shell_format(Path::new("C:\\a\\Makefile")),
        "a name with no extension is its own format rather than a shared empty one, so \
             two such files cannot trade associations"
    );
}

/// `answer_pin_job` returns `Some(PinPlanned::Walk)` for every `PinJob::Walk`: a folder
/// holding only the pinned file answers with that one-file order, an unreadable folder with
/// an empty `order`. The `PinAnswered` handler clears `pin_walk_wait` at once instead of
/// waiting out `PIN_JOB_GIVEUP`.
#[test]
fn a_walk_with_nowhere_to_go_is_answered_rather_than_left_outstanding() {
    let _every_file = WalkEveryFile::set();
    let mut config = CONFIG
        .lock()
        .expect("the configuration is not poisoned")
        .clone();
    // Shuffle switches off: deterministic linear folder list for both calls.
    config.pin_mode_audio_shuffle = false;
    config.pin_mode_image_shuffle = false;
    config.pin_mode_video_shuffle = false;

    // Folder holding only the pinned file (b.png, c.png removed from `walkable_folder`).
    let folder = walkable_folder("nowhere-to-go-alone");
    for picture in ["b.png", "c.png"] {
        let _ = std::fs::remove_file(folder.join(picture));
    }

    let answered = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.png"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = answered else {
        panic!("a walk is always answered, so the pin's arc can be taken down");
    };
    assert_eq!(
        walk.at,
        folder.join("a.png"),
        "a walk with nothing to step to stands on the file it was asked from, which is how \
             the loop is told the press is over rather than still out"
    );
    assert_eq!(
        walk.order,
        vec![folder.join("a.png")],
        "and the playlist is the one file there is"
    );
    let _ = std::fs::remove_dir_all(&folder);

    // Unreadable folder (`pin_navigation::scan` -> empty list) answers `Some(Walk)` like an empty one.
    let gone = answer_pin_job(&PinJob::Walk {
        at: PathBuf::from("C:\\no-such-folder-here\\a.png"),
        step: 1,
        anchor: None,
        config: Box::new(config),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(walk)) = gone else {
        panic!("a folder that cannot be read is answered like a folder with nothing in it");
    };
    assert!(
        walk.order.is_empty(),
        "and a folder with nothing walkable in it is an empty playlist: the wait ends on \
             the tick it lands, rather than the pin waiting out PIN_JOB_GIVEUP for a \
             question that was answered the moment it was asked"
    );
}

/// `paint_pin_spinner` blends the arc over the existing band only within the
/// `PIN_ARC_REACH` square around the band centre (never clears the band); it still draws over
/// an alpha-0 band, skips a band whose height or width is `<= 2 * PIN_ARC_REACH`, and is a
/// no-op after `pin_arc_set(None)`.
#[test]
fn the_pin_arc_leaves_the_band_it_is_drawn_over_except_where_it_is() {
    let (width, height) = (240u32, 200u32);
    // Opaque uniform band: any changed pixel is the arc's own.
    let band = |alpha: u8| {
        let mut surface = vec![40u8; (width as usize) * (height as usize) * 4];
        for pixel in surface.as_chunks_mut::<4>().0 {
            pixel[3] = alpha;
        }
        surface
    };
    let changed = |surface: &[u8], untouched: &[u8]| {
        surface
            .as_chunks::<4>()
            .0
            .iter()
            .zip(untouched.as_chunks::<4>().0.iter())
            .filter(|(drawn, was)| drawn != was)
            .count()
    };

    let untouched = band(255);
    pin_arc_set(Some(Instant::now() - Duration::from_millis(500)));

    let mut out = untouched.clone();
    paint_pin_spinner(&mut out, width, 0, height as i32);

    let drawn = changed(&out, &untouched);
    assert!(
        drawn > 0,
        "a window waiting for a file is painted with the arc, in the middle of its band"
    );

    // Every changed pixel lies within `PIN_ARC_REACH` of the band centre; outside that box
    // stays the old frame untouched.
    let outside = untouched
        .as_chunks::<4>()
        .0
        .iter()
        .zip(out.as_chunks::<4>().0.iter())
        .enumerate()
        .filter(|(_, (was, drawn))| was != drawn)
        .all(|(index, _)| {
            let (x, y) = (index as i32 % width as i32, index as i32 / width as i32);
            (x - width as i32 / 2).abs() <= PIN_ARC_REACH
                && (y - height as i32 / 2).abs() <= PIN_ARC_REACH
        });
    assert!(
        outside,
        "and it is drawn nowhere else: the rest of the band is the file the pin is showing"
    );

    // Alpha-0 band: `blend_pin_arc_pixel` writes premultiplied shade + coverage (layered
    // window pixel format).
    let clear = band(0);
    let mut over_nothing = clear.clone();
    paint_pin_spinner(&mut over_nothing, width, 0, height as i32);
    assert!(
        changed(&over_nothing, &clear) > 0,
        "an arc over an empty band is still an arc: the window says what it is waiting for"
    );

    // Band height `PIN_ARC_REACH * 2 - 1` (no room for a whole ring): untouched.
    let narrow = band(255);
    let mut cramped = narrow.clone();
    paint_pin_spinner(&mut cramped, width, 0, PIN_ARC_REACH * 2 - 1);
    assert_eq!(
        cramped, narrow,
        "and a band with no room for the arc keeps the file it is showing"
    );

    pin_arc_set(None);
    let mut after = untouched.clone();
    paint_pin_spinner(&mut after, width, 0, height as i32);
    assert_eq!(
        after, untouched,
        "and a window that is waiting for nothing is painted exactly as it was"
    );
}

/// `open_with_spot_in` centres an Open With list on the pin box's middle (not its corner),
/// keeping the list on a secondary display where the pin is rather than the system-centred
/// primary display.
#[test]
fn the_open_with_list_is_carried_onto_the_pin_s_box() {
    let room = ScreenBounds {
        left: 3440,
        top: -2160,
        right: 5360,
        bottom: -1080,
    };
    let pin = (3500, -2000, 4000, -1500);

    assert_eq!(
        open_with_spot_in(room, ((pin.0 + pin.2) / 2, (pin.1 + pin.3) / 2), (448, 624)),
        (3526, -2062),
        "centred on the pin's middle"
    );
}

/// `open_with_spot_in` clamps a list centred near a display edge wholly inside the room;
/// `centre_on_display` is the primary-display membership test `carry_open_with_window` uses
/// so only unmoved (system-centred) dialogs are carried.
#[test]
fn the_open_with_carry_leaves_a_moved_list_where_it_is() {
    let room = ScreenBounds {
        left: 3440,
        top: -2160,
        right: 5360,
        bottom: -1080,
    };
    let primary = ScreenBounds {
        left: 0,
        top: 0,
        right: 3440,
        bottom: 1440,
    };

    assert_eq!(
        open_with_spot_in(room, (3400, -1100), (448, 624)),
        (3440, -1704),
        "clamped onto the pin's display rather than off its edge"
    );
    assert!(
        centre_on_display((1720, 720), primary),
        "still where the system put it"
    );
    assert!(
        !centre_on_display((4400, -1620), primary),
        "carried by the user stays carried"
    );
}

/// `the_folder_and_the_file` splits a path for `reveal_in_explorer` (`Open Path`):
/// `(plain_path(parent), plain_path(path))`, stripping a `\\?\` verbatim prefix.
/// CONTRACT: bare name (no parent) -> None; Shell gets folder + full file path so Explorer
/// opens the folder with the file selected and scrolled to.
#[test]
fn open_path_names_the_folder_and_the_file_for_the_shell() {
    assert_eq!(
        the_folder_and_the_file(Path::new(r"\\?\C:\music\an album\a song.flac")),
        Some((
            r"C:\music\an album".to_string(),
            r"C:\music\an album\a song.flac".to_string()
        )),
        "the folder comes up, and the file in it is the one picked out"
    );

    assert_eq!(
        the_folder_and_the_file(Path::new("a song.flac")),
        None,
        "a bare name has no folder to come up on"
    );
}

/// Shuffled `PinStep::step` walks one permutation: each step is the next `order` entry; a
/// forward step from the last file with `progress >= order.len() - 1` respawns from the
/// current order (head = file just left, rest reshuffled) instead of ending.
#[test]
fn a_shuffled_walk_hears_every_sound_once_before_repeating() {
    let folder = sounded_folder("shuffle-bag");
    let sounds = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let at = folder.join("b.mp3");

    let mut walk = PinStep {
        at: at.clone(),
        from: at.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![at.clone(), folder.join("a.mp3"), folder.join("c.mp3")],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: None,
    };

    let first = walk.step().expect("a playlist of three has one to offer");
    let second = walk.step().expect("and then the other");
    assert_ne!(first, second, "one permutation has no repeats");
    assert!(sounds.contains(&first) && sounds.contains(&second));
    assert_ne!(first, at, "the file on screen is not a step");
    assert_ne!(second, at, "neither the first time nor the second");

    let third = walk
        .step()
        .expect("a spent playlist is respawned, not ended");
    assert!(sounds.contains(&third), "still only sounds");
    assert_ne!(third, second, "respawned from the file it stands on");
    assert_eq!(
        walk.order.first(),
        Some(&second),
        "with the respawn starting where the last permutation ran out"
    );
    let mut rest = walk.order[1..].to_vec();
    rest.sort();
    let mut expected = sounds.clone();
    expected.retain(|sound| sound != &second);
    expected.sort();
    assert_eq!(rest, expected, "and holding every other sound after it");
}

/// Anchor determines the pool: an Audio-anchored walk (`pin_nav_audio = Category`) walks
/// only mp3s; a picture-anchored walk with `pin_nav_image = All` walks every walkable file
/// (mp3s and pngs) in the folder.
#[test]
fn a_walk_is_anchored_on_the_first_file_pinned() {
    let folder = sounded_folder("shuffle-anchor");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_video = PinNavFileTypes::Category;
    config.pin_nav_audio = PinNavFileTypes::Category;
    // png anchors on Images; `pin_nav_image = All` makes the second walk end-to-end.
    config.pin_nav_image = PinNavFileTypes::All;
    config.pin_nav_others = PinNavFileTypes::All;
    // Shuffle off: a shuffled pool would restrict the walk to the anchor's own kind.
    config.pin_mode_audio_shuffle = false;
    config.pin_mode_image_shuffle = false;
    config.pin_mode_video_shuffle = false;

    let from_sound = answer_pin_job(&PinJob::Walk {
        at: folder.join("b.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(sound_walk)) = from_sound else {
        panic!("a walk is always answered");
    };
    assert!(
        sound_walk
            .order
            .iter()
            .all(|path| path.extension().is_some_and(|ext| ext == "mp3")),
        "anchored on a sound, the walk is sounds only: {:?}",
        sound_walk.order
    );

    let from_other = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.png"),
        step: 1,
        anchor: None,
        config: Box::new(config),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(other_walk)) = from_other else {
        panic!("a walk is always answered");
    };
    assert!(
        other_walk
            .order
            .iter()
            .any(|path| path.extension().is_some_and(|ext| ext == "mp3"))
            && other_walk
                .order
                .iter()
                .any(|path| path.extension().is_some_and(|ext| ext == "png")),
        "anchored on a picture whose switch is wide, the walk is end to end: {:?}",
        other_walk.order
    );
}

/// Anchor persists across presses: first press on `a.png` (`pin_nav_image = All`) steps onto
/// `b.mp3` in name order; second press from `b.mp3` reuses the stored `Images` anchor and
/// still walks end to end (png present in `order`). Regression: re-anchoring on the sound
/// collapsed the walk to mp3s only.
#[test]
fn a_press_after_a_sound_keeps_the_first_files_anchor() {
    let folder = sounded_folder("second-press");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_video = PinNavFileTypes::Category;
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_nav_image = PinNavFileTypes::All;
    config.pin_nav_others = PinNavFileTypes::All;
    // Shuffle off on the test-local config copy: a shuffled walk does not step to the folder
    // neighbour.
    config.pin_mode_audio_shuffle = false;
    config.pin_mode_image_shuffle = false;
    config.pin_mode_video_shuffle = false;

    // First press (`anchor: None`, `pin_nav_image = All`): anchors on the picture; name order
    // puts `b.mp3` after `a.png`; the answer stores `anchor = Some(Images)` for the next press
    // (`pin_walk_anchor`).
    let first = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.png"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(first_walk)) = first else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        first_walk.at,
        folder.join("b.mp3"),
        "the first press steps onto the sound beside the picture"
    );

    // Second press from `b.mp3` with `first_walk.anchor`: order still includes png files.
    let second = answer_pin_job(&PinJob::Walk {
        at: first_walk.at.clone(),
        step: 1,
        anchor: first_walk.anchor,
        config: Box::new(config),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(second_walk)) = second else {
        panic!("a walk is always answered");
    };
    assert!(
        second_walk
            .order
            .iter()
            .any(|path| path.extension().is_some_and(|ext| ext == "png")),
        "anchored on the first file pinned, the walk stays end to end after landing on a \
         sound: {:?}",
        second_walk.order
    );
}

/// Shuffle session across presses: each `PinJob::Walk` carries the pin's held walk
/// (`PinJob::Walk.session`), and `answer_pin_job` reconciles against that order instead of
/// redrawing a permutation. One spawned permutation of `sounds.len() - 1` steps hears every
/// other sound once; the next press respawns from the pool (head = file walked to).
#[test]
fn a_shuffle_hears_every_sound_once_across_presses() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-across-presses");
    std::fs::write(folder.join("d.mp3"), vec![0u8; 8]).expect("a file a test can write");
    let sounds = [
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
        folder.join("d.mp3"),
    ];
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_mode_audio_shuffle = true;

    // Each press passes the held walk as `session`; the answer re-reads the folder and
    // carries the playlist (`answer_pin_job`).
    let mut held: Option<PinStep> = None;
    let mut heard = Vec::new();
    // One permutation = head (`a.mp3`) + 3 pool sounds -> 3 steps before respawn.
    for _ in 0..sounds.len() - 1 {
        let at = held
            .as_ref()
            .map_or_else(|| folder.join("a.mp3"), |walk| walk.at.clone());
        let answer = answer_pin_job(&PinJob::Walk {
            at,
            step: 1,
            anchor: None,
            config: Box::new(config.clone()),
            session: held.clone().map(Box::new),
            to_the_end: None,
        });
        let Some(PinPlanned::Walk(walk)) = answer else {
            panic!("a walk is always answered");
        };
        assert!(walk.shuffle, "the pin's shuffle is asked of every press");
        heard.push(walk.at.clone());
        held = Some(walk);
    }

    // All `sounds.len() - 1` landed files distinct; none is the starting `a.mp3`.
    let mut distinct = heard.clone();
    distinct.sort();
    distinct.dedup();
    assert_eq!(
        distinct.len(),
        heard.len(),
        "every sound is heard once before any of them is heard again: {heard:?}"
    );
    assert_eq!(
        distinct.len(),
        sounds.len() - 1,
        "and the permutation is the whole pool"
    );
    assert!(
        !heard.contains(&folder.join("a.mp3")),
        "the file the pin started on is not one of them: it is already showing"
    );

    // Spent permutation (`progress >= order.len() - 1` at the last file, `step > 0`): respawn
    // from the fresh pool.
    let spent = answer_pin_job(&PinJob::Walk {
        at: held.as_ref().expect("a held walk").at.clone(),
        step: 1,
        anchor: None,
        config: Box::new(config),
        session: held.map(Box::new),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(again)) = spent else {
        panic!("a walk is always answered");
    };
    assert!(
        sounds.contains(&again.at),
        "a spent playlist is respawned from the pool rather than ending the walk: {:?}",
        again.at
    );
    assert_eq!(
        again.order.first(),
        Some(&again.from),
        "and the respawn starts on the file it stands on, with every other sound after it"
    );
    let mut rest = again.order[1..].to_vec();
    rest.sort();
    let mut expected: Vec<PathBuf> = sounds
        .iter()
        .filter(|sound| *sound != &again.from)
        .cloned()
        .collect();
    expected.sort();
    assert_eq!(rest, expected);
}

/// Shuffle playlist navigation: a step back is the previous `order` entry (`landed -> a.mp3`),
/// not a folder neighbour or a redraw; the following forward step returns to `landed`.
/// CONTRACT: `order` stays identical across both steps (`answer_pin_job` session carry).
#[test]
fn a_step_back_is_the_file_it_came_from_and_forward_returns_to_it() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-back-forward");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_mode_audio_shuffle = true;

    // First step from `a.mp3` onto `D` = `order[1]` of the spawned shuffled playlist.
    let first = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(first_walk)) = first else {
        panic!("a walk is always answered");
    };
    let landed = first_walk.at.clone();
    assert_ne!(
        landed,
        folder.join("a.mp3"),
        "a shuffle does not step onto the screen"
    );
    assert_eq!(
        first_walk.order.first(),
        Some(&folder.join("a.mp3")),
        "the playlist starts on the file the pin was standing on"
    );
    let order = first_walk.order.clone();

    // Step -1: previous playlist entry = `a.mp3`, not the name neighbour of `D`.
    let back = answer_pin_job(&PinJob::Walk {
        at: landed.clone(),
        step: -1,
        anchor: first_walk.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(first_walk.clone())),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(back_walk)) = back else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        back_walk.at,
        folder.join("a.mp3"),
        "a step back lands on the file the walk came from"
    );
    assert_eq!(
        back_walk.order, order,
        "along the same playlist a step back does not redraw"
    );

    // Step +1 on the same playlist returns to `D`, not a fresh draw.
    let forward = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: back_walk.anchor,
        config: Box::new(config),
        session: Some(Box::new(back_walk.clone())),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(forward_walk)) = forward else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        forward_walk.at, landed,
        "a step forward lands on the file it was interrupted on"
    );
    assert_eq!(forward_walk.order, order, "along the same playlist still");
}

/// `PinStep::step_over` and `pin_step_off`: an unshowable file advances forward along the
/// playlist and bumps `missed`; once `missed >= order.len() - 1` (or no walk was given)
/// `held` stays `None` so the caller shows the failure mark.
#[test]
fn a_file_that_could_not_be_shown_is_stepped_over_onto_the_next_file() {
    let folder = sounded_folder("shuffle-step-over");
    let sounds = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let mut walk = PinStep {
        at: sounds[1].clone(),
        from: sounds[1].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.clone(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: None,
    };

    let stepped_over = walk.step_over().expect("a file beside it to step onto");
    assert_eq!(
        stepped_over, sounds[2],
        "the walk carries on to the next file of the playlist"
    );
    assert_eq!(walk.missed, 1, "and the miss is counted");

    // Wraps once to `sounds[0]` (missed 1 -> 2); the next `pin_step_off` hits
    // `missed >= order.len() - 1` and leaves `spent = None` so the caller marks the failure.
    let mut held: Option<PinStep> = None;
    pin_step_off(Some(walk), &mut held);
    let walk = held.expect("the walk wraps to try the first file");
    assert_eq!(walk.at, sounds[0]);
    let mut spent: Option<PinStep> = None;
    pin_step_off(Some(walk), &mut spent);
    assert!(
        spent.is_none(),
        "the walk that has run out of files is not held, so nothing is asked for again"
    );

    // No walk (`pin_step_off(None, ..)`): queues nothing; caller shows the failure mark.
    let mut none_left: Option<PinStep> = None;
    pin_step_off(None, &mut none_left);
    assert!(
        none_left.is_none(),
        "a failure with no walk under it queues nothing: navigation moves forward only, so a \
             folder with one broken file in it can be walked past with Next"
    );
}

/// `ask_pin_walk` snapshots the pin's held walk (`PinUp::walk`) into `PinJob::Walk.session`
/// on every press, including a press for a different file (`b.mp3`), so the planner can
/// continue the same playlist instead of reading a new one.
#[test]
fn a_press_asks_with_the_walk_the_pin_is_standing_on() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = sounded_folder("session-carried");

    // Pin standing on `a.mp3` with a held walk set directly via `stand_pin_walk`.
    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = folder.join("a.mp3");
    stand_pin(Some(pin));
    let held = PinStep {
        at: folder.join("a.mp3"),
        from: folder.join("a.mp3"),
        direction: 1,
        to_the_end: None,
        order: vec![folder.join("a.mp3"), folder.join("b.mp3")],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    };
    stand_pin_walk(Some(held.clone()));

    assert!(
        ask_pin_walk(folder.join("a.mp3"), 1, held.anchor),
        "the press is asked"
    );
    let job = PIN_JOBS
        .0
        .lock()
        .ok()
        .and_then(|mut pending| pending.take())
        .expect("a job the planner is holding");
    let PinJob::Walk { at, session, .. } = job else {
        panic!("a press asks the planner for a walk");
    };
    assert_eq!(at, folder.join("a.mp3"));
    let session = session.expect("the walk the pin is standing on comes with the question");
    assert_eq!(
        session.order, held.order,
        "with the playlist it is standing on"
    );

    // Press for a later file (`b.mp3`) still carries the held `order`: the planner re-anchors
    // to the on-screen file in that order (`PinStep::advance`).
    assert!(
        ask_pin_walk(folder.join("b.mp3"), 1, held.anchor),
        "the press is asked"
    );
    let job = PIN_JOBS
        .0
        .lock()
        .ok()
        .and_then(|mut pending| pending.take())
        .expect("a job the planner is holding");
    let PinJob::Walk { session, .. } = job else {
        panic!("a press asks the planner for a walk");
    };
    let session = session.expect("the playlist comes with every question the pin asks");
    assert_eq!(session.order, held.order);

    stand_pin(None);
    stand_pin(previous_pin);
}

/// `pin_walk_synced_its_playlist` copies `order`/`shuffle`/`anchor` from an answered walk
/// onto the pin's held walk without moving it: `held.at` stays the file still loading while
/// `held.order` becomes the playlist the next press steps.
#[test]
fn a_playlist_an_answer_made_goes_onto_the_pin_without_moving_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = sounded_folder("session-drew");
    let sounds = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];

    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = sounds[0].clone();
    stand_pin(Some(pin));
    // Held walk on the pin; the answered walk below carries a reconciled order.
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.clone(),
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));

    // Answered walk (`at = sounds[1]`): synced onto the held walk, not installed yet.
    pin_walk_synced_its_playlist(&PinStep {
        at: sounds[1].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: vec![sounds[0].clone(), sounds[1].clone(), sounds[2].clone()],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    });

    let held = pin_state()
        .and_then(|state| state.walk().cloned())
        .expect("the pin is standing on a walk");
    assert_eq!(
        held.order,
        vec![sounds[0].clone(), sounds[1].clone(), sounds[2].clone()],
        "the answered playlist is the one the next press steps, so it cannot start another"
    );
    assert_eq!(
        held.at, sounds[0],
        "and the pin has not moved: the file is still being read"
    );

    stand_pin(None);
    stand_pin(previous_pin);
}

/// Keyboard press road: `ask_pin(PinCommand::Next)` -> `pin_command_request` ->
/// `step_pinned_file` -> `ask_pin_walk(at, 1, pin_walk_anchor(..))`. Drives the chain twice:
/// first press carries `anchor: None` and answers with `anchor = Some(Images)`; second press
/// passes that anchor and the answer still walks end to end (png in `order`), not mp3-only.
#[test]
fn a_key_press_walks_the_first_files_anchor_like_a_button_does() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    // Clear `PIN_JOBS` first so a job left by another test is not taken as this test's.
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    // `ask_pin_walk` clones global `CONFIG`: set nav/shuffle switches here and restore below.
    let was = {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = (
            config.pin_nav_video,
            config.pin_nav_audio,
            config.pin_nav_image,
            config.pin_nav_others,
        );
        config.pin_nav_video = PinNavFileTypes::Category;
        config.pin_nav_audio = PinNavFileTypes::Category;
        config.pin_nav_image = PinNavFileTypes::All;
        config.pin_nav_others = PinNavFileTypes::All;
        // Shuffle off: a shuffled walk does not step to the folder neighbour.
        let shuffled = (
            config.pin_mode_audio_shuffle,
            config.pin_mode_image_shuffle,
            config.pin_mode_video_shuffle,
        );
        config.pin_mode_audio_shuffle = false;
        config.pin_mode_image_shuffle = false;
        config.pin_mode_video_shuffle = false;
        (was, shuffled)
    };

    let folder = sounded_folder("key-press");
    let take_job = || {
        PIN_JOBS
            .0
            .lock()
            .ok()
            .and_then(|mut pending| pending.take())
    };
    // One press through `pin_command_request`; `navigating = true` keeps the liveness check
    // from closing the media-less test pin.
    let press = |anchor: Option<crate::formats::routing::NavCategory>| {
        let mut request = None;
        let mut wait = None;
        let mut started = None;
        let mut offset = 0.0;
        let mut paused = None;
        ask_pin(PinCommand::Next);
        unsafe {
            pin_command_request(
                HWND(0x1000 as *mut _),
                &mut request,
                &mut wait,
                &mut started,
                &mut offset,
                &mut paused,
                true,
                anchor,
            );
        }
        assert!(
            request.is_none(),
            "a walk press asks the planner, not for an end"
        );
        assert!(wait.is_some(), "and the pin waits on the folder read");
    };

    // First press (`anchor: None`, no held walk): planner resolves Images from `a.png`.
    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = folder.join("a.png");
    stand_pin(Some(pin));
    press(None);
    let Some(PinJob::Walk {
        at,
        step,
        anchor,
        config,
        ..
    }) = take_job()
    else {
        panic!("a key press asks the planner for a walk");
    };
    assert_eq!(at, folder.join("a.png"));
    assert_eq!(
        anchor, None,
        "a first press anchors on the file it stands on"
    );
    let job = PinJob::Walk {
        at,
        step,
        anchor,
        config,
        session: None,
        to_the_end: None,
    };
    let Some(PinPlanned::Walk(first_walk)) = answer_pin_job(&job) else {
        panic!("a walk is always answered");
    };
    assert!(
        first_walk.anchor.is_some(),
        "and the answer keeps the anchor"
    );
    assert_eq!(
        first_walk.at,
        folder.join("b.mp3"),
        "stepping onto the sound beside the picture"
    );

    // Second press on `b.mp3` with the first walk held: job anchor must match `first_walk.anchor`.
    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = first_walk.at.clone();
    stand_pin(Some(pin));
    let held: Option<PinStep> = Some(first_walk.clone());
    stand_pin_walk(held);
    press(pin_walk_anchor(&None));
    let Some(PinJob::Walk { anchor, config, .. }) = take_job() else {
        panic!("a second key press asks the planner for a walk");
    };
    assert_eq!(
        anchor, first_walk.anchor,
        "a key press reuses the first file's anchor rather than the sound's"
    );
    let job = PinJob::Walk {
        at: first_walk.at.clone(),
        anchor,
        step: 1,
        config,
        session: None,
        to_the_end: None,
    };
    let Some(PinPlanned::Walk(second_walk)) = answer_pin_job(&job) else {
        panic!("a walk is always answered");
    };
    assert!(
        second_walk
            .order
            .iter()
            .any(|path| path.extension().is_some_and(|ext| ext == "png")),
        "so the walk stays end to end after landing on a sound: {:?}",
        second_walk.order
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_nav_video = was.0 .0;
        config.pin_nav_audio = was.0 .1;
        config.pin_nav_image = was.0 .2;
        config.pin_nav_others = was.0 .3;
        config.pin_mode_audio_shuffle = was.1 .0;
        config.pin_mode_image_shuffle = was.1 .1;
        config.pin_mode_video_shuffle = was.1 .2;
    }
    stand_pin(previous_pin);
}

/// Mirror of the picture anchor test: Audio walk (`Audio → Same Category`,
/// `pin_nav_audio = Category`) stays mp3-only across presses even though the folder holds pngs.
#[test]
fn a_press_after_a_sound_keeps_a_sound_anchor_sounds_only() {
    let folder = sounded_folder("second-press-mirror");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_video = PinNavFileTypes::Category;
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_nav_others = PinNavFileTypes::All;

    let first = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(first_walk)) = first else {
        panic!("a walk is always answered");
    };
    assert!(
        first_walk
            .order
            .iter()
            .all(|path| path.extension().is_some_and(|ext| ext == "mp3")),
        "anchored on a sound, the first press walks sounds only: {:?}",
        first_walk.order
    );

    let second = answer_pin_job(&PinJob::Walk {
        at: first_walk.at.clone(),
        step: 1,
        anchor: first_walk.anchor,
        config: Box::new(config),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(second_walk)) = second else {
        panic!("a walk is always answered");
    };
    assert!(
        second_walk
            .order
            .iter()
            .all(|path| path.extension().is_some_and(|ext| ext == "mp3")),
        "anchored on a sound, the second press still walks sounds only: {:?}",
        second_walk.order
    );
}

/// `take_pin_pick` contract: while `awaiting` (box wait pending) a parked walk yields no pick
/// and stays parked; once answered, the walk's `at` is picked with the walk attached and
/// `user_named = false`; a retried pick of that same file is the walk's own step; a file the
/// user named in the walk's folder keeps the playlist (`user_named = true`), one in another
/// folder drops it (`step = None`).
#[test]
fn a_pick_retried_after_its_box_lands_carries_the_parked_walk() {
    let folder = sounded_folder("pick-parked");
    let order = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let parked = || {
        Some(PinStep {
            at: order[1].clone(),
            from: order[0].clone(),
            direction: 1,
            to_the_end: None,
            order: order.clone(),
            missed: 0,
            shuffle: true,
            progress: 0,
            anchor: None,
        })
    };

    // `awaiting = true`: returns None even with a parked walk (caller skips re-planning).
    let mut walk = parked();
    assert!(
        take_pin_pick(&mut None, &mut None, &mut None, &mut walk, true).is_none(),
        "a walk parked for a file still waited on is not picked up until the wait ends"
    );
    assert!(walk.is_some(), "and the parked walk stays parked");

    // `awaiting = false`, no named pick: takes `walk.at`, returns the walk as step, clears slot.
    let mut walk = parked();
    let Some((path, step, user_named)) =
        take_pin_pick(&mut None, &mut None, &mut None, &mut walk, false)
    else {
        panic!("the walk's own step is the pick where the user named nothing");
    };
    assert_eq!(path, order[1]);
    assert!(!user_named, "the walk's own step names nothing");
    assert!(step.is_some(), "with the playlist it is a step of");
    assert!(walk.is_none(), "taken, not copied");

    // Retried pick (`pin_pick = order[1]`, same as `walk.at`): `user_named = false` so the
    // `Update Preview` gate in `src/ui/preview_window/event_loop.rs` admits it as a walk step.
    let mut walk = parked();
    let mut retry = Some(order[1].clone());
    let Some((path, step, user_named)) =
        take_pin_pick(&mut retry, &mut None, &mut None, &mut walk, false)
    else {
        panic!("the retried pick is taken up");
    };
    assert_eq!(path, order[1]);
    assert!(step.is_some(), "carrying the playlist across the wait");
    assert!(
        !user_named,
        "a retried step of the walk is the walk's own, not a file the user named"
    );
    // User-named file in the walk's folder: `same_folder` keeps the walk; `user_named = true`.
    let mut walk = parked();
    let mut named = Some(order[2].clone());
    let Some((path, step, user_named)) =
        take_pin_pick(&mut named, &mut None, &mut None, &mut walk, false)
    else {
        panic!("a file the user named is taken up");
    };
    assert_eq!(path, order[2]);
    assert!(
        step.is_some(),
        "a listing pick moves the pointer, not the playlist"
    );
    assert!(user_named);

    // User-named file outside the walk's folder: walk dropped (`step = None`), next walk
    // anchors on the picked file.
    let mut walk = parked();
    let elsewhere = folder.join("..").join("elsewhere").join("z.mp3");
    let mut named = Some(elsewhere.clone());
    let Some((path, step, _)) = take_pin_pick(&mut named, &mut None, &mut None, &mut walk, false)
    else {
        panic!("a file the user named is taken up");
    };
    assert_eq!(path, elsewhere);
    assert!(
        step.is_none(),
        "a pick in another folder starts fresh rather than carrying the playlist over"
    );
}

/// `install_walk` contract: an arriving walk wins; with `walk = None` a held walk survives
/// only when `held.at` and `path` share a folder (`same_folder`), so listing picks in the
/// walk's folder keep the playlist and picks elsewhere start fresh.
#[test]
fn installing_a_pick_in_the_walks_folder_keeps_the_playlist() {
    let folder = sounded_folder("install-keeps");
    let order = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let held = || {
        Some(PinStep {
            at: order[1].clone(),
            from: order[0].clone(),
            direction: 1,
            to_the_end: None,
            order: order.clone(),
            missed: 0,
            shuffle: true,
            progress: 0,
            anchor: None,
        })
    };

    // Walk step: arriving walk wins -> `at` stays `order[1]`.
    let installed = install_walk(held(), held(), &order[1]);
    assert_eq!(installed.map(|walk| walk.at), Some(order[1].clone()));

    // Named file in the same folder, no arriving walk: held walk kept with its `order`.
    let installed = install_walk(held(), None, &order[2]);
    let walk = installed.expect("the playlist rides behind a listing pick");
    assert_eq!(
        walk.order, order,
        "the next press steps this order, not a fresh draw"
    );

    // Other folder or no held walk: None.
    let elsewhere = PathBuf::from("C:\\elsewhere\\z.mp3");
    assert!(
        install_walk(held(), None, &elsewhere).is_none(),
        "a pick in another folder anchors the walk that follows on itself"
    );
    assert!(
        install_walk(None, None, &order[0]).is_none(),
        "and a trigger with nothing behind it stays one"
    );
}

/// End-to-end session walk through loop helpers: `ask_pin_walk` carries the held walk in the
/// job, `answer_pin_job` answers it, `pin_walk_synced_its_playlist` updates the held order,
/// `take_pin_pick` yields the step, and `install_walk` plus the follow-up take-up `install`
/// writes it back. A listing pick in the folder joins the playlist; Back and Forward step
/// the same `order` around it.
#[test]
fn a_pin_walks_its_playlist_press_after_press_through_its_own_session() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }
    let _every_file = WalkEveryFile::set();
    let was_shuffle = {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = config.pin_mode_audio_shuffle;
        config.pin_mode_audio_shuffle = true;
        was
    };
    let folder = sounded_folder("press-after-press");
    let sounds = [
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];

    // Trigger: pin on `a.mp3`, `PinUp::walk = None`.
    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = folder.join("a.mp3");
    stand_pin(Some(pin));
    stand_pin_walk(None);

    // One press mirrors the loop: ask (session carried), answer, sync, take pick, install
    // walk + path, then the follow-up `install` take-up on the landed file.
    let press = |step: i32| -> PinStep {
        let at = pinned_path().expect("the pin is standing somewhere");
        let anchor = pin_walk_anchor(&None);
        assert!(ask_pin_walk(at.clone(), step, anchor), "the press is asked");
        let job = PIN_JOBS
            .0
            .lock()
            .ok()
            .and_then(|mut pending| pending.take())
            .expect("a job the planner is holding");
        let Some(PinPlanned::Walk(walk)) = answer_pin_job(&job) else {
            panic!("a walk is always answered");
        };
        assert_eq!(walk.from(), at, "the answer is to the press that asked");
        pin_walk_synced_its_playlist(&walk);
        let Some((path, step_walk, _)) = take_pin_pick(
            &mut None,
            &mut None,
            &mut None,
            &mut Some(walk.clone()),
            false,
        ) else {
            panic!("the walk's own step is the pick");
        };
        assert_eq!(path, walk.at);
        let held = pin_state().and_then(|state| state.walk().cloned());
        let installed = install_walk(held, step_walk, &path);
        stand_pin_walk(installed.clone());
        if let Some(mut state) = pin_state() {
            if let Some(pin) = state.pin_mut() {
                pin.path = path.clone();
            }
        }
        // Follow-up take-up (`install_pinned_media` queues it): fresh `PinnedPreview` for the
        // landed file must inherit the walk from the standing pin (`same_folder`).
        let mut again = overlay_pin((0, 0, 100, 100), PinChrome::always());
        again.path = path;
        install(again);
        installed.expect("the pin holds the walk it is standing on")
    };

    // Two presses: `a.mp3 -> X -> Y` along the spawned playlist.
    let first = press(1);
    let second = press(1);
    assert_ne!(first.at, folder.join("a.mp3"));
    assert_ne!(second.at, first.at);
    assert!(sounds.contains(&first.at) && sounds.contains(&second.at));
    let order = second.order.clone();
    assert_eq!(order.first(), Some(&folder.join("a.mp3")));

    // Listing pick in the folder (`clicked`): `take_pin_pick` returns no walk; `install_walk`
    // keeps the held playlist.
    let clicked = sounds
        .iter()
        .find(|sound| **sound != second.at && **sound != folder.join("a.mp3"))
        .expect("a sound the walk has not stood on yet")
        .clone();
    let held = pin_state().and_then(|state| state.walk().cloned());
    let mut pin_pick = Some(clicked.clone());
    let Some((path, step_walk, _)) =
        take_pin_pick(&mut pin_pick, &mut None, &mut None, &mut None, false)
    else {
        panic!("a file the user named is taken up");
    };
    assert_eq!(path, clicked);
    // Pick arm installs with `step_walk = None`: held playlist kept; pin path moves to `clicked`.
    let installed = install_walk(held, step_walk, &path);
    assert!(
        installed.is_some(),
        "the playlist rides behind a listing pick"
    );
    stand_pin_walk(installed);
    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.path = clicked.clone();
        }
    }

    // Press -1 from `clicked`: planner re-anchors to it in the carried order; previous entry
    // is `expected`.
    let back = press(-1);
    let position = order
        .iter()
        .position(|file| file == &clicked)
        .expect("the clicked file is on the playlist it joined");
    let expected = if position == 0 {
        order.last().expect("a playlist of sounds").clone()
    } else {
        order[position - 1].clone()
    };
    assert_eq!(
        back.at, expected,
        "a step back is the previous file of the playlist, even after a listing pick"
    );
    assert_eq!(back.order, order, "along the same playlist still");

    // Press +1 returns to `clicked`.
    let forward = press(1);
    assert_eq!(
        forward.at, clicked,
        "a step forward lands on the file it was interrupted on"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_shuffle = was_shuffle;
    }
    stand_pin(None);
    stand_pin(previous_pin);
}

/// `install` carries the standing pin's `PinUp::walk` when old and new pin paths share a
/// folder (`same_folder`): re-installing the same file keeps the walk and its `order`; a pin
/// in another folder drops it. WHY: a take-up that dropped the walk reset navigation to a
/// fresh first permutation, so Previous wrapped to a file never shown.
#[test]
fn a_pin_taken_up_again_on_its_own_file_keeps_the_walk() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = sounded_folder("take-up-keeps");
    let order = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let walk = || PinStep {
        at: order[1].clone(),
        from: order[0].clone(),
        direction: 1,
        to_the_end: None,
        order: order.clone(),
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    };

    let mut pin = overlay_pin((0, 0, 100, 100), PinChrome::always());
    pin.path = order[1].clone();
    stand_pin(Some(pin));
    stand_pin_walk(Some(walk()));

    // Take-up: same box and file, fresh `PinnedPreview` through `install`.
    let mut again = overlay_pin((0, 0, 100, 100), PinChrome::always());
    again.path = order[1].clone();
    install(again);

    let held = pin_state().and_then(|state| state.walk().cloned());
    let held = held.expect("the playlist the pin was navigating survives its own take-up");
    assert_eq!(
        held.order, order,
        "and it is the same playlist, not another draw"
    );
    assert_eq!(held.at, order[1], "standing where the install left it");

    // Take-up in another folder: walk dropped.
    let mut elsewhere = overlay_pin((0, 0, 100, 100), PinChrome::always());
    elsewhere.path = PathBuf::from("C:\\elsewhere\\z.mp3");
    install(elsewhere);
    assert!(
        pin_state()
            .and_then(|state| state.walk().cloned())
            .is_none(),
        "a take-up in another folder has nothing behind it to carry"
    );

    stand_pin(None);
    stand_pin(previous_pin);
}

/// Session reuse requires matching `anchor` and `shuffle` (`answer_pin_job`): toggling
/// `pin_mode_audio_shuffle` off makes the next press return the fresh folder list (not the
/// held shuffled order); toggling it on spawns a fresh shuffled playlist from the on-screen file.
#[test]
fn throwing_the_shuffle_off_walks_the_folders_own_order() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-thrown-off");
    let sounds = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;

    // Shuffled spawn: `shuffled.at` is `order[1]`, not `a.mp3`.
    let first = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(shuffled)) = first else {
        panic!("a walk is always answered");
    };
    assert!(shuffled.shuffle);

    // Shuffle off with the shuffled walk as session: mismatch -> fresh linear list.
    config.pin_mode_audio_shuffle = false;
    let second = answer_pin_job(&PinJob::Walk {
        at: shuffled.at.clone(),
        step: 1,
        anchor: shuffled.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(shuffled.clone())),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(linear)) = second else {
        panic!("a walk is always answered");
    };
    assert!(
        !linear.shuffle,
        "the walk stops shuffling with the shuffle off"
    );
    assert_eq!(
        linear.order, sounds,
        "and walks the folder's own order instead of the playlist still in hand"
    );

    // Shuffle back on with linear session: spawns a fresh playlist headed by `linear.at`.
    config.pin_mode_audio_shuffle = true;
    let third = answer_pin_job(&PinJob::Walk {
        at: linear.at.clone(),
        step: 1,
        anchor: linear.anchor,
        config: Box::new(config),
        session: Some(Box::new(linear.clone())),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(reshuffled)) = third else {
        panic!("a walk is always answered");
    };
    assert!(reshuffled.shuffle);
    assert_eq!(
        reshuffled.order.first(),
        Some(&linear.at),
        "a fresh playlist starts on the file the pin is showing"
    );
    let mut rest = reshuffled.order[1..].to_vec();
    rest.sort();
    let mut expected: Vec<PathBuf> = sounds
        .iter()
        .filter(|sound| *sound != &linear.at)
        .cloned()
        .collect();
    expected.sort();
    assert_eq!(rest, expected, "and holds every other sound after it");
}

/// Every `answer_pin_job` walk forgets the folder cache and reconciles a carried shuffled
/// session order against the fresh `[audio]` pool: files deleted since leave, new files are
/// appended at the end without a respawn; a linear walk still returns the sorted folder list.
#[test]
fn a_shuffled_playlist_takes_new_files_on_the_end_and_drops_deleted_ones() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-reconciled");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;

    // Trigger spawn + step 1: `spawned.at` is the landed file (`order[1]`), `order.len() == 3`.
    let first = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: None,
        config: Box::new(config.clone()),
        session: None,
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(spawned)) = first else {
        panic!("a walk is always answered");
    };
    assert_eq!(spawned.order.len(), 3);

    // Delete a file that is not `spawned.at` (the on-screen file is kept by `same_file` even
    // if gone), add `d.mp3`; second press reconciles (progress not spent -> no respawn).
    let victim = spawned
        .order
        .iter()
        .find(|file| *file != &spawned.at)
        .expect("a playlist of three has a file the pin is not standing on")
        .clone();
    std::fs::write(folder.join("d.mp3"), vec![0u8; 8]).expect("a file a test can write");
    std::fs::remove_file(&victim).expect("a file a test can delete");
    let second = answer_pin_job(&PinJob::Walk {
        at: spawned.at.clone(),
        step: 1,
        anchor: spawned.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(spawned.clone())),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(reconciled)) = second else {
        panic!("a walk is always answered");
    };
    assert!(
        !reconciled.order.contains(&victim),
        "a file deleted since leaves the playlist: {:?}",
        reconciled.order
    );
    assert_eq!(
        reconciled.order.last(),
        Some(&folder.join("d.mp3")),
        "and a file copied in goes on the end of it: {:?}",
        reconciled.order
    );

    // Linear walk: fresh sorted folder list; `d.mp3` sorts into place and the victim is absent.
    config.pin_mode_audio_shuffle = false;
    let third = answer_pin_job(&PinJob::Walk {
        at: folder.join("a.mp3"),
        step: 1,
        anchor: reconciled.anchor,
        config: Box::new(config),
        session: Some(Box::new(reconciled)),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(linear)) = third else {
        panic!("a walk is always answered");
    };
    let mut expected = vec![
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
        folder.join("d.mp3"),
    ];
    expected.retain(|file| file != &victim);
    assert_eq!(
        linear.order, expected,
        "a linear walk is the folder's own order, additions in their sorted place and \
         deletions gone: {:?}",
        linear.order
    );
}

/// Shuffled playlist always contains the showing file: `around_the_showing_file` keeps it
/// exactly once in the slot the walk stands on, so Next steps from it and Previous returns
/// to it. Covers Audio/Images/Video anchors on both spawn and carried-session roads
/// (`PinJob::Walk.session` with moved-on `at`, or a session order lacking the showing file).
#[test]
fn a_shuffled_playlist_is_built_around_the_file_the_pin_is_showing() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-around");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_nav_image = PinNavFileTypes::Category;
    config.pin_nav_video = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;
    config.pin_mode_image_shuffle = true;
    config.pin_mode_video_shuffle = true;
    std::fs::write(folder.join("a.mp4"), vec![0u8; 8]).expect("a file a test can write");
    std::fs::write(folder.join("b.mp4"), vec![0u8; 8]).expect("a file a test can write");

    let pool_of = |anchor: crate::formats::routing::NavCategory, config: &AppConfig| {
        let claims: &crate::formats::lists::List = match anchor {
            crate::formats::routing::NavCategory::Audio => &crate::formats::lists::AUDIO,
            crate::formats::routing::NavCategory::Video => &crate::formats::lists::VIDEO,
            _ => &crate::formats::lists::IMAGE,
        };
        pin_navigation::list_for(&folder.join("a.png"), Some(anchor), config, false)
            .expect("a folder a test can read")
            .into_iter()
            .filter(|path| claims.claims(path, config))
            .collect::<Vec<PathBuf>>()
    };

    for (anchor, showing) in [
        (crate::formats::routing::NavCategory::Audio, "b.mp3"),
        (crate::formats::routing::NavCategory::Images, "b.png"),
        (crate::formats::routing::NavCategory::Video, "a.mp4"),
    ] {
        let at = folder.join(showing);
        let pool = pool_of(anchor, &config);
        assert!(pool.len() >= 2, "a pool of {showing} and one beside it");

        // Spawned playlist (`session: None`) + first Next step.
        let answer = answer_pin_job(&PinJob::Walk {
            at: at.clone(),
            step: 1,
            anchor: Some(anchor),
            config: Box::new(config.clone()),
            session: None,
            to_the_end: None,
        });
        let Some(PinPlanned::Walk(first)) = answer else {
            panic!("a walk is always answered");
        };
        assert!(first.shuffle, "{showing}: the pin's shuffle is on");
        assert_eq!(
            first.order.first(),
            Some(&at),
            "{showing}: the spawned playlist starts on the file the pin is showing"
        );
        assert_eq!(
            first
                .order
                .iter()
                .filter(|file| pin_navigation::same_file(file, &at))
                .count(),
            1,
            "{showing}: and holds it once, so only one slot is where the user was"
        );
        let landed = first.at.clone();
        assert!(!pin_navigation::same_file(&landed, &at));

        // Previous (step -1) from the landed file returns to `at` = `order[0]`.
        let answer = answer_pin_job(&PinJob::Walk {
            at: landed.clone(),
            step: -1,
            anchor: first.anchor,
            config: Box::new(config.clone()),
            session: Some(Box::new(first.clone())),
            to_the_end: None,
        });
        let Some(PinPlanned::Walk(back)) = answer else {
            panic!("a walk is always answered");
        };
        assert_eq!(
            back.at, at,
            "{showing}: a step back lands on the file the walk came from"
        );
    }

    // Carried session with moved-on `at`: `session.at = c.mp3` (stepped to, still loading)
    // while the pin asks about `a.mp3`; order `[a, c, b]` already holds `a.mp3`, so unchanged;
    // step -1 from `a.mp3` wraps to `b.mp3`.
    let showing = folder.join("a.mp3");
    let stepped_to = folder.join("c.mp3");
    let session = PinStep {
        at: stepped_to.clone(),
        from: showing.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![showing.clone(), stepped_to.clone(), folder.join("b.mp3")],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    };
    let answer = answer_pin_job(&PinJob::Walk {
        at: showing.clone(),
        step: -1,
        anchor: session.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(session)),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(back)) = answer else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        back.order,
        vec![showing.clone(), stepped_to.clone(), folder.join("b.mp3")],
        "a playlist whose own head is the file on screen is carried on as it is"
    );
    assert_eq!(
        back.at,
        folder.join("b.mp3"),
        "and a step back from the file the pin is showing is the file before it on the ring"
    );

    // Carried session whose order lacks the showing file (`a.mp3`): `around_the_showing_file`
    // inserts it once (at the standing slot, or appended via pool additions); a step back from
    // the next landed file returns to `a.mp3`.
    let showing = folder.join("a.mp3");
    let elsewhere = folder.join("b.mp3");
    let session = PinStep {
        at: showing.clone(),
        from: showing.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![elsewhere.clone(), folder.join("c.mp3")],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    };
    let answer = answer_pin_job(&PinJob::Walk {
        at: showing.clone(),
        step: 1,
        anchor: session.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(session)),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(first)) = answer else {
        panic!("a walk is always answered");
    };
    assert!(
        first
            .order
            .iter()
            .filter(|file| pin_navigation::same_file(file, &showing))
            .count()
            == 1,
        "the file on screen is on the carried playlist once, so one step back reaches it"
    );
    let landed = first.at.clone();
    let answer = answer_pin_job(&PinJob::Walk {
        at: landed.clone(),
        step: -1,
        anchor: first.anchor,
        config: Box::new(config.clone()),
        session: Some(Box::new(first)),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(back)) = answer else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        back.at, showing,
        "so a step back lands on the file the walk came from"
    );

    // Order-only ask (`step: 0`) on session `[c, b, a]` with at = c: showing file already at
    // the standing slot; `around_the_showing_file` dedupes only, order and at unchanged.
    let session = PinStep {
        at: stepped_to.clone(),
        from: showing.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![stepped_to.clone(), folder.join("b.mp3"), showing.clone()],
        missed: 0,
        shuffle: true,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    };
    let answer = answer_pin_job(&PinJob::Walk {
        at: stepped_to.clone(),
        step: 0,
        anchor: session.anchor,
        config: Box::new(config),
        session: Some(Box::new(session)),
        to_the_end: None,
    });
    let Some(PinPlanned::Walk(held)) = answer else {
        panic!("a walk is always answered");
    };
    assert_eq!(
        held.order,
        vec![stepped_to.clone(), folder.join("b.mp3"), showing.clone()],
        "the slot the walk stands on is the file on screen, and the order it was never on is \
         not one it is stepped from"
    );
    assert_eq!(held.at, stepped_to, "and the walk has not moved");
}

/// One shuffled permutation across presses: `answer_pin_job` carries `session.order` while
/// `anchor`/`shuffle` match, so no press redraws it (a respawn happens only on a spent
/// forward step from the last file). For each press sequence, stepping back/forward within
/// the permutation returns to `pinned` with `order` unchanged throughout.
#[test]
fn a_shuffled_walk_comes_back_to_the_pinned_file_however_far_it_went_either_way() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-anchored");
    std::fs::write(folder.join("d.mp3"), vec![0u8; 8]).expect("a file a test can write");
    std::fs::write(folder.join("e.mp3"), vec![0u8; 8]).expect("a file a test can write");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;
    let pinned = folder.join("b.mp3");

    for presses in [
        vec![-1, 1],
        vec![-1, -1, 1, 1],
        vec![-1, -1, -1, 1, 1, 1],
        vec![1, 1, 1, -1, -1, -1],
        vec![-1, 1, -1, 1, 1, -1],
    ] {
        // Mirror the loop: each press passes the previous answer as `session`.
        let mut held: Option<PinStep> = None;
        let mut at = pinned.clone();
        let mut order: Option<Vec<PathBuf>> = None;
        for press in &presses {
            let answer = answer_pin_job(&PinJob::Walk {
                at: at.clone(),
                step: *press,
                anchor: held.as_ref().and_then(|walk| walk.anchor),
                config: Box::new(config.clone()),
                session: held.clone().map(Box::new),
                to_the_end: None,
            });
            let Some(PinPlanned::Walk(walk)) = answer else {
                panic!("a walk is always answered");
            };
            assert!(walk.shuffle, "{presses:?}: the pin's shuffle is on");
            if let Some(order) = order.as_ref() {
                assert_eq!(
                    &walk.order, order,
                    "{presses:?}: a press does not draw a second permutation, whatever way it                      goes"
                );
            } else {
                order = Some(walk.order.clone());
                assert_eq!(
                    walk.order.first(),
                    Some(&pinned),
                    "{presses:?}: the playlist starts on the file the pin is showing"
                );
            }
            at = walk.at.clone();
            held = Some(walk);
        }

        assert_eq!(
            at, pinned,
            "{presses:?}: a walk that goes back as far as it went forward is back on the file the              pin was taken up on"
        );
        assert_eq!(
            held.as_ref().map(|walk| walk.order.clone()),
            order,
            "{presses:?}: and it walked the one playlist all the way"
        );
    }
}

/// Direction of the first press does not change the playlist shape: spawning with step -1 or
/// +1 yields the showing file at `order[0]` plus every other sound after it. A press the
/// other way walks the same order back to the showing file (`step -1` first wraps head ->
/// last then `+1` wraps back; `step +1` first lands on `order[1]` then `-1` returns to
/// `order[0]`) rather than reading the permutation as spent.
#[test]
fn a_previous_pressed_first_walks_the_same_playlist_as_a_next() {
    let _every_file = WalkEveryFile::set();
    let folder = sounded_folder("shuffle-back-first");
    let mut config = CONFIG.lock().expect("the configuration").clone();
    config.pin_nav_audio = PinNavFileTypes::Category;
    config.pin_mode_audio_shuffle = true;
    let showing = folder.join("b.mp3");
    let sounds = [
        folder.join("a.mp3"),
        folder.join("b.mp3"),
        folder.join("c.mp3"),
    ];

    for first_step in [-1, 1] {
        // Spawned playlist + first press (`step = first_step`).
        let answer = answer_pin_job(&PinJob::Walk {
            at: showing.clone(),
            step: first_step,
            anchor: None,
            config: Box::new(config.clone()),
            session: None,
            to_the_end: None,
        });
        let Some(PinPlanned::Walk(first)) = answer else {
            panic!("a walk is always answered");
        };
        assert!(
            first.shuffle,
            "{first_step}: the walk shuffles with the pin's shuffle on"
        );
        assert_eq!(
            first.order.first(),
            Some(&showing),
            "{first_step}: the playlist starts on the file the pin is showing"
        );
        let mut rest = first.order[1..].to_vec();
        rest.sort();
        assert_eq!(
            rest,
            sounds
                .iter()
                .filter(|sound| **sound != showing)
                .cloned()
                .collect::<Vec<PathBuf>>(),
            "{first_step}: and holds every other sound after it, whichever way the first press \
             goes: {:?}",
            first.order
        );

        // Opposite press on the same session: lands on `showing` and keeps `order` unchanged.
        let landed = first.at.clone();
        let answer = answer_pin_job(&PinJob::Walk {
            at: landed.clone(),
            step: -first_step,
            anchor: first.anchor,
            config: Box::new(config.clone()),
            session: Some(Box::new(first.clone())),
            to_the_end: None,
        });
        let Some(PinPlanned::Walk(back)) = answer else {
            panic!("a walk is always answered");
        };
        assert_eq!(
            back.at, showing,
            "{first_step}: a press the other way lands on the file the walk came from"
        );
        assert_eq!(
            back.order, first.order,
            "{first_step}: along the playlist the trigger spawned, and not a second one"
        );
        assert_eq!(
            back.order.len(),
            sounds.len(),
            "{first_step}: every sound is on it once"
        );
    }
}
