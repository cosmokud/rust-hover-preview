use super::*;

/// One distinct `HoverScales` value per field (all 9 differ), so a test changes one setting and
/// leaves the other eight fixed; an arm that reads a neighbour's field fails its assert.
fn one_scale_per_kind() -> HoverScales {
    HoverScales {
        picture: PreviewScale::Percent(11),
        animated: PreviewScale::Percent(12),
        video: PreviewScale::Percent(13),
        ebook: PreviewScale::Percent(14),
        document: PreviewScale::Percent(15),
        vector: PreviewScale::Percent(16),
        design: PreviewScale::Percent(17),
        font: PreviewScale::Percent(18),
        model: PreviewScale::Percent(19),
    }
}

/// Every display-room kind follows the one setting it names, returned through `fit_reduced`.
/// Every value in `one_scale_per_kind` is below 100, so each answer is `FitToScreenReduced(n)` and
/// the distinct `n` says which setting was read.
///
/// WHY the table exists: a per-arm share read the wrong field and disagreed with the loader (a
/// picture laid out at the vector share). Reading the answer back through `scale_of_kind` — what
/// `effective_preview_scale_of` calls for every road — makes "every kind follows its own" a claim,
/// and the distinct values make an arm that reads a neighbour's field fail.
/// XREF: `src/ui/preview_window/preview_scale.rs::scale_of_kind`,
/// `src/ui/preview_window/preview_scale.rs::fit_reduced`.
#[test]
fn every_kind_follows_the_one_setting_it_names() {
    let scales = one_scale_per_kind();

    for (kind, setting, expected) in [
        (PreviewType::Ebook, "ebook_scale", scales.ebook),
        (PreviewType::Libre, "document_scale", scales.document),
        (PreviewType::Calibre, "ebook_scale", scales.ebook),
        (PreviewType::Design, "design_scale", scales.design),
        (PreviewType::Vector, "vector_scale", scales.vector),
        // Models: f3d draws a scene at whatever box it is asked for, so the answer is
        // `fit_reduced(model_scale)` — a share of the room, not an own-pixel size.
        (PreviewType::Models, "model_scale", scales.model),
        (PreviewType::Fonts, "font_scale", scales.font),
    ] {
        let path = std::env::temp_dir().join(format!("scale-of-kind-{setting}"));
        // The path need not exist: these `scale_of_kind` arms read no file, and each answer is
        // display room either way.
        let hover = HoverFacts::read(&path);
        assert_eq!(
            scale_of_kind(kind, &hover, scales),
            fit_reduced(expected),
            "{kind:?} follows {setting} and nothing else"
        );
    }
}

/// The two scale-basis rules, told apart: `fit_reduced` turns any configured scale into display
/// room (`Percent(n)` with `n < 100` -> `FitToScreenReduced(n)`; `Percent(>= 100)` and
/// `FitToScreen` -> `FitToScreen`), while `bitmap_at_display_scale` turns it into own-pixel percent
/// (`FitToScreen` -> `Percent(100)`; `Percent(n)` and `FitToScreenReduced(n)` -> `Percent(n)`).
///
/// WHY they differ: a page has no pixels of its own and is laid out at any box, so display room is
/// free quality; a bitmap is only as good as its pixels, and stretching it enlarges without adding
/// detail. `FitToScreen` is the plain split (whole room vs 100% own size) and a reduced fit the same
/// split at n% (room vs own pixels). The bug this rules out is a kind reaching the wrong rule: a
/// document handed a bitmap's share is placed against a box nothing will draw it into.
/// XREF: `src/ui/preview_window/preview_scale.rs::fit_reduced`,
/// `src/ui/preview_window/preview_scale.rs::bitmap_at_display_scale`.
#[test]
fn a_page_takes_the_display_and_a_bitmap_takes_its_own_size() {
    for configured in [
        PreviewScale::Percent(100),
        PreviewScale::Percent(250),
        PreviewScale::FitToScreen,
        PreviewScale::FitToScreenReduced(40),
    ] {
        assert_eq!(
            fit_reduced(configured),
            match configured {
                PreviewScale::Percent(percent) if percent < 100 => {
                    PreviewScale::FitToScreenReduced(percent)
                }
                // A reduced fit the configuration already holds is kept as it is.
                PreviewScale::FitToScreenReduced(_) => configured,
                _ => PreviewScale::FitToScreen,
            },
            "a page at {configured:?} is a share of the display's room"
        );
        assert_eq!(
            bitmap_at_display_scale(configured),
            match configured {
                PreviewScale::Percent(percent) => PreviewScale::Percent(percent),
                // Bitmap side: `FitToScreen` is 100% of the picture's own size, never more;
                // `Percent(n)` and `FitToScreenReduced(n)` are n% of that own size.
                PreviewScale::FitToScreenReduced(percent) => PreviewScale::Percent(percent),
                PreviewScale::FitToScreen => PreviewScale::Percent(100),
            },
            "and a bitmap at {configured:?} is a share of its own, so a fit never enlarges \
                 one to fill a display"
        );
    }

    // The plain fit named on both sides: whole room for a page, own size for a bitmap.
    assert_ne!(
        fit_reduced(PreviewScale::FitToScreen),
        bitmap_at_display_scale(PreviewScale::FitToScreen),
        "a fit is the room for a page and the picture's own size for a bitmap"
    );
}

/// `Images`: `animated_scale_for` returns `Some(scales.animated)` only when `animated != picture`
/// and the file head declares a sequence (`image_is_animated`); equal scales return `None` and the
/// answer is `picture`.
///
/// WHY equal scales short-circuit: the `Images` arm is the only one whose answer depends on a head
/// probe (`image_is_animated` -> `head::picture_nature`, cached `HEADS`), and `scale_of_kind` runs
/// on the thread that pumps this window's messages. A fresh install has both settings at
/// `Percent(100)` (`DEFAULT_PREVIEW_SCALE_PERCENT`, `DEFAULT_ANIMATED_SCALE_PERCENT`), so the
/// common hover skips the probe.
/// XREF: `src/ui/preview_window/preview_scale.rs::animated_scale_for`.
#[test]
fn a_picture_asks_the_file_about_moving_only_when_the_two_sizes_differ() {
    let animated = std::env::temp_dir().join("scale-of-kind-animated.gif");
    write_test_gif(&animated, 2);
    let still = std::env::temp_dir().join("scale-of-kind-still.gif");
    write_test_gif(&still, 1);

    let differing = HoverScales {
        picture: PreviewScale::Percent(100),
        animated: PreviewScale::Percent(25),
        ..one_scale_per_kind()
    };
    assert_eq!(
        scale_of_kind(PreviewType::Images, &HoverFacts::read(&animated), differing),
        PreviewScale::Percent(25),
        "a file whose own head says it moves is drawn at the animation's share"
    );
    assert_eq!(
        scale_of_kind(PreviewType::Images, &HoverFacts::read(&still), differing),
        PreviewScale::Percent(100),
        "and one holding a single frame is a picture like any other"
    );

    // Same files with `animated == picture`: the probe is skipped and both answer `picture`.
    let alike = HoverScales {
        picture: PreviewScale::Percent(100),
        animated: PreviewScale::Percent(100),
        ..one_scale_per_kind()
    };
    for path in [&animated, &still] {
        assert_eq!(
            scale_of_kind(PreviewType::Images, &HoverFacts::read(path), alike),
            PreviewScale::Percent(100),
            "{} follows the picture's share, and the file is not read to find that out",
            path.display()
        );
    }
}

// These tests take no room (`src/ui/preview_window/tests.rs::the_room_to_itself`): they touch only
// temp fixtures and the path-keyed `video_geometry_cache`, never the preview's shared window or
// media state.

/// Write a one-pixel, two-colour GIF with `frames` image blocks (`0x2C`): more than one block is an
/// animation, one block is a still — the whole of what `src/formats/head.rs::gif_is_animated` and
/// the loader key on. Real bytes rather than a mock, because both read the file's structure.
fn write_test_gif(path: &Path, frames: usize) {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(b"GIF89a");
    bytes.extend_from_slice(&[1, 0, 1, 0]); // one pixel square
    bytes.push(0xF0); // a global colour table, two entries
    bytes.push(0); // background colour index
    bytes.push(0); // pixel aspect ratio
    bytes.extend_from_slice(&[0, 0, 0, 255, 255, 255]); // black and white

    for _ in 0..frames {
        bytes.push(0x2C); // an image descriptor
        bytes.extend_from_slice(&[0, 0, 0, 0, 1, 0, 1, 0, 0]); // at 0,0, one pixel
        bytes.push(2); // the LZW code size
        bytes.extend_from_slice(&[2, 0x4C, 0x01, 0]); // one block of one code, then the end
    }

    bytes.push(0x3B); // the trailer
    std::fs::write(path, bytes).expect("a written GIF");
}

/// A decode asked to begin at `resume_at` answers from that place onward, each frame carrying its
/// `file_index`; the stream continues down the file from there, then replays from frame 0 so the
/// head lands in front of the tail.
///
/// A playing pin's box change resumes at its playhead
/// (`src/ui/preview_window/pin_install.rs::keep_animation_place`). The startup answer is the tail
/// from `resume_at` (`ANIMATION_STARTUP_FRAMES` frames), pass 1 continues after
/// `resume_at + ANIMATION_STARTUP_FRAMES`, and the `began_part_way` replay supplies the head; the
/// head pass stops at `resume_at` so the tail is not held twice, and `sync_shared_frames` inserts
/// the head before the tail by `file_index`, keeping `current_frame_of_file()` on the resumed place.
/// XREF: `src/ui/preview_window/animated.rs::load_animated_gif`,
/// `src/ui/preview_window/media_data.rs::sync_shared_frames`.
#[test]
fn a_decode_begun_at_a_place_answers_from_it_and_the_stream_goes_on_from_there() {
    let folder = std::env::temp_dir().join("rhp-animated-resume-fixtures");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let gif = folder.join("resumed.gif");
    write_test_gif(&gif, 8);

    let mut loaded = load_animated_gif(
        &gif,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        4,
    )
    .expect("a file decoded from its fifth frame is still the animation it is");

    assert_eq!(
        loaded.frames.len(),
        ANIMATION_STARTUP_FRAMES,
        "the startup answer is the frames from the place onward, not a file begun again"
    );
    assert_eq!(
        loaded.current_frame_of_file(),
        Some(4),
        "and the frame the preview opens on is the place the decode was asked to begin at"
    );
    assert_eq!(
        ids(&loaded),
        vec![4, 5],
        "the ids are the frames' own, from the file's first frame"
    );

    // Pass 1 continues the same decoder after the startup answer (`resume_at +
    // ANIMATION_STARTUP_FRAMES`), not from frame 0.
    let deadline = Instant::now() + Duration::from_secs(10);
    while ids(&loaded).len() < 4 && Instant::now() < deadline {
        loaded.sync_shared_frames();
        std::thread::sleep(Duration::from_millis(5));
    }
    let run = ids(&loaded);
    assert!(
        [4, 5, 6, 7].iter().all(|place| run.contains(place)),
        "the streamed frames continue the file's run from the place the startup answer ended, \
         rather than restarting it at zero ({run:?})"
    );
    assert!(
        run.windows(2).all(|pair| pair[0] < pair[1]),
        "and the run is the file in its own order however much of its head has arrived ({run:?})"
    );

    // Past the tail the stream owes the file's head: `began_part_way` replays from frame 0, the
    // head pass stops at `resume_at`, and `all_frames_loaded` is set only once the whole file is in
    // hand (head + tail).
    while !loaded.is_fully_loaded() && Instant::now() < deadline {
        loaded.sync_shared_frames();
        std::thread::sleep(Duration::from_millis(5));
    }
    loaded.sync_shared_frames();
    assert!(loaded.is_fully_loaded(), "the decoder finished the file");
    assert_eq!(
        ids(&loaded),
        (0..8).collect::<Vec<_>>(),
        "the head lands in front of the tail, so a file decoded whole is the file in its own order \
         rather than the part a decode begun at the fifth frame happened to have — and the tail is \
         not held twice under the head"
    );
    assert_eq!(
        loaded.current_frame_of_file(),
        Some(4),
        "and the playhead is still on the place the box change asked for, though four frames now \
         stand in front of it"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A decode asked to start at frame 0 decodes the file once, not twice: pass 1 continues after the
/// `ANIMATION_STARTUP_FRAMES` frames the startup answer already holds (`skip_frames`), and
/// `began_part_way` is false for `resume_at == 0`, so no replay pass runs.
///
/// Reading the startup skip as a part-way decode re-decodes every animation a second time — its
/// tail held under its head and the memory window filled twice as fast.
/// XREF: `src/ui/preview_window/animated.rs::load_animated_gif`.
#[test]
fn a_decode_begun_at_the_files_first_frame_is_the_whole_file_once() {
    let folder = std::env::temp_dir().join("rhp-animated-startup-fixtures");
    std::fs::create_dir_all(&folder).expect("a fixture folder");
    let gif = folder.join("whole.gif");
    write_test_gif(&gif, 8);

    let mut loaded = load_animated_gif(
        &gif,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("a file read from its first frame is the animation it is");
    assert_eq!(
        loaded.current_frame_of_file(),
        Some(0),
        "the preview opens on the file's first frame"
    );

    let deadline = Instant::now() + Duration::from_secs(10);
    while !loaded.is_fully_loaded() && Instant::now() < deadline {
        loaded.sync_shared_frames();
        std::thread::sleep(Duration::from_millis(5));
    }
    loaded.sync_shared_frames();
    assert!(loaded.is_fully_loaded(), "the decoder finished the file");
    assert_eq!(
        ids(&loaded),
        (0..8).collect::<Vec<_>>(),
        "every frame of the file once and in order, rather than the file decoded again over itself"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `file_index` of the frames in hand, in `frames` order.
fn ids(media: &MediaData) -> Vec<usize> {
    media.frames.iter().map(|frame| frame.file_index).collect()
}

/// `MediaData::show_the_frame` seeks an animation to an already-decoded frame by `file_index` by
/// moving `current_frame` (no decode), resets the frame clock, and answers `false` for a frame not
/// in hand.
///
/// WHY: a track drag names one frame per column, and a decode per column lags the hand. A miss
/// answers "not in hand" so the caller asks for a decode instead of snapping to a neighbour.
/// XREF: `src/ui/preview_window/media_data.rs::show_the_frame`.
#[test]
fn a_frame_in_hand_is_a_playhead_put_down_on_it() {
    let mut media = a_playing_media(&[5, 6, 7, 0, 1, 2, 3, 4]);
    media.last_frame_time = Instant::now() - Duration::from_millis(500);

    assert!(
        media.show_the_frame(2),
        "a frame of the file this media holds"
    );
    assert_eq!(
        media.current_frame_of_file(),
        Some(2),
        "the frame the file carries that id at"
    );
    assert_eq!(
        media.current_frame, 5,
        "at the place in the list it has, which is not the id it carries"
    );

    // The hand's frame starts its own delay now, not the previous frame's clock.
    assert!(
        media.last_frame_time.elapsed() < Duration::from_millis(50),
        "the frame the hand took the picture to is a frame that begins here"
    );

    // A frame the media does not hold answers `false` and leaves the playhead where it was: the
    // caller's cue to ask for a decode, not to snap to a neighbour.
    assert!(!media.show_the_frame(9), "a frame this media does not hold");
    assert_eq!(
        media.current_frame_of_file(),
        Some(2),
        "and it did not move"
    );
}

/// An `AnimatedGif` `MediaData` holding the given `file_index` values, decoded whole
/// (`all_frames_loaded` true, no `shared_frames`), so only the playhead moves.
fn a_playing_media(file_indices: &[usize]) -> MediaData {
    let frame = |file_index: usize| {
        let mut frame = ImageFrame::new(vec![0u8; 4], 1, 1, 1000);
        frame.file_index = file_index;
        Arc::new(frame)
    };
    let mut media = static_image_media(frame(file_indices[0]), MediaType::AnimatedGif);
    media.frames = file_indices.iter().copied().map(frame).collect();
    media.all_frames_loaded = Some(Arc::new(AtomicBool::new(true)));
    media
}

/// `PreviewType::Videos`: with the probe answered (`video_geometry_cache` hit),
/// `effective_preview_scale_of` returns `scales.video` raw, whatever `picture` is; while
/// `video_probe_due` holds it returns `Percent(100)` (the spinner's fixed wait box), so neither
/// setting moves an unprobed hover.
/// XREF: `src/ui/preview_window/dimensions.rs::video_probe_due`,
/// `src/ui/preview_window/preview_scale.rs::scale_of_kind`.
#[test]
fn a_video_follows_its_own_scale() {
    let video = PathBuf::from(r"C:\clips\holiday.mp4");
    let unprobed = PathBuf::from(r"C:\clips\not-probed-yet.mp4");

    assert_eq!(
        effective_preview_scale(
            &unprobed,
            HoverScales {
                video: PreviewScale::Percent(50),
                picture: PreviewScale::Percent(400),
                ..hover_scales()
            }
        ),
        PreviewScale::Percent(100),
        "a video the probe has not answered for waits in the spinner's own box"
    );

    // The probe's answer is cached per file + `FileVersion` (`VideoGeometryKey`), the state a hover
    // is in when its `VideoProbed` replay is laid out.
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: video.clone(),
            version: file_version(&video),
        },
        ProbedGeometry::Measured(VideoGeometry {
            width: 1920,
            height: 1080,
            frame_width: 1920,
            frame_height: 1080,
            crop: None,
            duration: None,
            subtitles: SubtitleStreams::default(),
            sidecar: None,
            derived: None,
            subtitle_codecs: Vec::new(),
            attachment_codecs: Vec::new(),
            subtitle_extraction_failed: false,
        }),
    );

    assert_eq!(
        effective_preview_scale(
            &video,
            HoverScales {
                video: PreviewScale::Percent(50),
                picture: PreviewScale::Percent(400),
                ..hover_scales()
            }
        ),
        PreviewScale::Percent(50),
        "a measured video follows its own share, not the picture's"
    );

    assert_eq!(
        effective_preview_scale(
            &video,
            HoverScales {
                video: PreviewScale::FitToScreen,
                ..hover_scales()
            }
        ),
        PreviewScale::FitToScreen,
        "and taking the whole of its own size is a share it is offered too"
    );
}

/// `Scaling → Video` bases, told apart: `FitToScreen`/`FitToScreenReduced(n)` are display-room
/// shares (fit up or down, then n% of that room); `Percent(n)` is n% of the film's own pixels.
///
/// A video is not a bitmap for this question whatever engine plays it: once its player has a window
/// up the preview is a box the film is drawn into (media-engine frames in this app's window;
/// mpv/ffplay's own window at the same box), so a fit is the size the film is watched at, up as
/// well as down. One function (`effective_preview_scale_of`) answers every road — hover layout,
/// cold pin take-up, reset size, pin swap measure — so a hover and a pin cannot disagree; the
/// pinned side is asserted through its test-only wrapper `effective_preview_scale`.
/// Regression guarded: hover once read `By Screen 50%` as 50% of the film's pixels (320x180) while
/// the pin read half the room (1920x1080).
/// XREF: `src/ui/preview_window/preview_scale.rs::effective_preview_scale_of`,
/// `src/ui/preview_window/pixels.rs::scale_dimensions`.
#[test]
fn a_hovered_video_fills_the_room_at_a_fit_and_takes_the_screen_share_below_one() {
    let small = PathBuf::from(r"C:\clips\holiday.mp4");
    let large = PathBuf::from(r"C:\clips\concert-4k.mp4");
    let room = (3840u32, 2160u32);

    for (path, shape) in [(small.clone(), (1920u32, 1080u32)), (large, (7680, 4320))] {
        video_geometry_cache().insert(
            VideoGeometryKey {
                path: path.clone(),
                version: file_version(&path),
            },
            ProbedGeometry::Measured(VideoGeometry {
                width: shape.0,
                height: shape.1,
                frame_width: shape.0,
                frame_height: shape.1,
                crop: None,
                duration: None,
                subtitles: SubtitleStreams::default(),
                sidecar: None,
                derived: None,
                subtitle_codecs: Vec::new(),
                attachment_codecs: Vec::new(),
                subtitle_extraction_failed: false,
            }),
        );
    }

    let at_fit = HoverScales {
        video: PreviewScale::FitToScreen,
        ..hover_scales()
    };
    let hover = HoverFacts::read(&small);
    let hover_large = HoverFacts::read(Path::new(r"C:\clips\concert-4k.mp4"));

    // Smaller than the room: a fit stretches a 1080p film to the whole 4K room. The box comes from
    // `scale_dimensions` (via `scale_in_room`), so the fit is measured as a size, not just a variant.
    assert_eq!(
        scale_dimensions(
            1920,
            1080,
            room.0,
            room.1,
            effective_preview_scale_of(&hover, at_fit)
        ),
        (3840, 2160),
        "a 1080p film fitted to a 4K display is stretched over the whole work area, which is the \
             size it is watched at"
    );

    // The pinned road's wrapper (`effective_preview_scale`) returns the same fit as the hover's
    // `effective_preview_scale_of`.
    assert_eq!(
        effective_preview_scale_of(&hover, at_fit),
        effective_preview_scale(&small, at_fit),
        "a hover's fit and a pin's fit are the same fit, so a film does not change size when it is \
             pinned"
    );

    // Larger than the room: a fit still fits it down.
    assert_eq!(
        scale_dimensions(
            7680,
            4320,
            room.0,
            room.1,
            effective_preview_scale_of(&hover_large, at_fit)
        ),
        (3840, 2160),
        "a 8K film fitted to a 4K display is still fitted down to it"
    );

    assert_eq!(
        effective_preview_scale_of(
            &hover,
            HoverScales {
                video: PreviewScale::Percent(150),
                ..hover_scales()
            }
        ),
        PreviewScale::Percent(150),
        "and a percentage above 100 enlarges, because that is the user asking for it rather \
             than a fit guessing"
    );

    assert_eq!(
        effective_preview_scale_of(&hover, hover_scales()),
        PreviewScale::Percent(100),
        "which is also what the app starts at, so a fresh install shows a film at its own size \
             and still does"
    );

    // `By Screen 50%` (`FitToScreenReduced(50)`) is 50% of the fitted room, kept as a reduced fit
    // rather than read as own pixels: a 1080p film on a 4K display is 1920x1080.
    let at_half_fit = HoverScales {
        video: PreviewScale::FitToScreenReduced(50),
        ..hover_scales()
    };
    assert_eq!(
        effective_preview_scale_of(&hover, at_half_fit),
        PreviewScale::FitToScreenReduced(50),
        "a reduced fit is kept as the share of the room it is, rather than read as a share of the \
         film's own pixels"
    );
    assert_eq!(
        scale_dimensions(
            1920,
            1080,
            room.0,
            room.1,
            effective_preview_scale_of(&hover, at_half_fit)
        ),
        (1920, 1080),
        "a 1080p film at `By Screen 50%` on a 4K display is 1920x1080: half of the fitted room, \
         which is the whole of the display at the film's shape"
    );
    assert_ne!(
        effective_preview_scale_of(&hover, at_half_fit),
        effective_preview_scale_of(
            &hover,
            HoverScales {
                video: PreviewScale::Percent(50),
                ..hover_scales()
            }
        ),
        "and `By Screen 50%` and `By Own Size 50%` are two sizes for one film, not one setting \
         written twice"
    );

    // Pinned fit equals hover fit: `effective_preview_scale` (the test wrapper) and
    // `effective_preview_scale_of` both return `scales.video`, and `scale_dimensions` gives 3840x2160.
    assert_eq!(
        scale_dimensions(
            1920,
            1080,
            room.0,
            room.1,
            effective_preview_scale(&small, at_fit)
        ),
        (3840, 2160),
        "a pinned window is fitted to its media at a fit, media and all, and a maximize is \
             a maximize"
    );

    // Pinned reduced fit equals hover reduced fit: `FitToScreenReduced(50)` of the room, 1920x1080 —
    // what a hand pins does not change size under one setting.
    assert_eq!(
        scale_dimensions(
            1920,
            1080,
            room.0,
            room.1,
            effective_preview_scale(&small, at_half_fit)
        ),
        (1920, 1080),
        "a pinned window is fitted to the room a reduced fit names, reduced"
    );

    // Same answer again for the double-click reset road
    // (`src/ui/preview_window/pin_geometry.rs::reset_pinned_size`), which calls the same
    // `effective_preview_scale_of`: a window put back to the settings' size is taken up again under
    // the same scale.
    assert_eq!(
        scale_dimensions(
            1920,
            1080,
            room.0,
            room.1,
            effective_preview_scale(&small, at_half_fit)
        ),
        (1920, 1080),
        "a size worked out again is the share a take-up of the film is given, which is the whole \
         of what the two roads agreeing means"
    );
}

/// `animated_scale` applies to moving GIF/PNG/WebP pictures, decided by file bytes
/// (`src/formats/head.rs::picture_nature`), not by name: an animated PNG is named `.png`, and a
/// single-frame GIF is a still picture that keeps `preview_scale`.
#[test]
fn an_animation_follows_its_own_scale_and_a_still_keeps_the_pictures() {
    let folder = std::env::temp_dir().join("rhp-animated-scale-fixtures");
    std::fs::create_dir_all(&folder).expect("a fixture folder");

    let animated_gif = folder.join("animated.gif");
    write_test_gif(&animated_gif, 2);
    let still_gif = folder.join("still.gif");
    write_test_gif(&still_gif, 1);
    let animated_apng = folder.join("animated.png");
    write_test_png(&animated_apng, true);
    let still_png = folder.join("still.png");
    write_test_png(&still_png, false);

    let scales = HoverScales {
        picture: PreviewScale::Percent(100),
        animated: PreviewScale::Percent(25),
        ..hover_scales()
    };

    assert_eq!(
        effective_preview_scale(&animated_gif, scales),
        PreviewScale::Percent(25),
        "a GIF with two frames is an animation"
    );
    assert_eq!(
        effective_preview_scale(&still_gif, scales),
        PreviewScale::Percent(100),
        "a GIF with one frame is a picture"
    );
    assert_eq!(
        effective_preview_scale(&animated_apng, scales),
        PreviewScale::Percent(25),
        "a PNG whose chunks say it animates is an animation"
    );
    assert_eq!(
        effective_preview_scale(&still_png, scales),
        PreviewScale::Percent(100),
        "a PNG without the animation control chunk is a picture"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `src/formats/head.rs::webp_is_animated` walks RIFF chunks by length: `ANIM` before any picture
/// chunk is an animation; `VP8 ` or `VP8L` ends the walk as a picture.
/// The fixture writes lengths and even padding only, no checksums: the probe never reads chunk
/// bodies or pixels — frame decoding is the loader's question.
#[test]
fn a_webp_is_an_animation_when_its_container_says_so() {
    let folder = std::env::temp_dir().join("rhp-webp-probe-fixtures");
    std::fs::create_dir_all(&folder).expect("a fixture folder");

    let chunk = |kind: &[u8; 4], body: &[u8]| {
        let mut bytes = kind.to_vec();
        bytes.extend_from_slice(&(body.len() as u32).to_le_bytes());
        bytes.extend_from_slice(body);
        if body.len() % 2 == 1 {
            bytes.push(0); // chunks are padded to an even length
        }
        bytes
    };
    let riff = |chunks: Vec<u8>| {
        let mut bytes = b"RIFF".to_vec();
        bytes.extend_from_slice(&((chunks.len() + 4) as u32).to_le_bytes());
        bytes.extend_from_slice(b"WEBP");
        bytes.extend_from_slice(&chunks);
        bytes
    };

    let mut animated_chunks = chunk(b"VP8X", &[0x02, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    animated_chunks.extend_from_slice(&chunk(b"ANIM", &[0; 6]));
    animated_chunks.extend_from_slice(&chunk(b"ANMF", &[0; 16]));
    let animated_path = folder.join("animated.webp");
    std::fs::write(&animated_path, riff(animated_chunks)).expect("a written WebP");

    let still_path = folder.join("still.webp");
    std::fs::write(&still_path, riff(chunk(b"VP8 ", &[0; 4]))).expect("a written WebP");

    assert!(image_is_animated(&animated_path), "an `ANIM` chunk");
    assert!(!image_is_animated(&still_path), "a plain picture");
    assert!(
        !image_is_animated(&folder.join("missing.webp")),
        "a file that is not there is not an animation"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Every animated `MediaType` streams until its decode finishes, maps to `PreviewType::Images`, and
/// has a bubble picture.
///
/// WHY the list is hand-maintained: `MediaData::is_streaming` derives from
/// `MediaType::is_animation` (`is_animation() && !is_fully_loaded() && !stream_has_finished()`). A
/// new animated kind left out of `MediaType::is_animation` still decodes and advances, but falls
/// out of `is_streaming`, `should_draw_streaming_overlay`, `MediaData::show_the_frame` seeking and
/// the pin zoom/pause rules with no compile error: `MediaType` is not `#[non_exhaustive]`, and this
/// literal list is not tied to its variants.
/// XREF: `src/ui/preview_window/media_types.rs::MediaType::is_animation`.
#[test]
fn every_animated_kind_drains_its_queue() {
    for media_type in [
        MediaType::AnimatedGif,
        MediaType::AnimatedApng,
        MediaType::AnimatedWebP,
        MediaType::AnimatedHeif,
        MediaType::AnimatedJxl,
    ] {
        // `is_streaming` requires `!is_fully_loaded()` and `!stream_has_finished()`, so a finished
        // decode is not streaming whatever the kind is; ask the kind of one that has not finished.
        let media = MediaData {
            frames: vec![],
            shared_frames: None,
            all_frames_loaded: Some(Arc::new(AtomicBool::new(false))),
            known_total_frames: None,
            current_frame: 0,
            last_frame_time: Instant::now(),
            media_type,
            stream_cancel: None,
            video_process: None,
            loading_start: None,
            text_state: None,
            audio_scale: None,
            animation: AnimationPlayback::default(),
            paused: false,
            shown_for_the_hand: None,
        };

        assert!(
            media.is_streaming(),
            "{media_type:?} is decoded on its own thread and its queue must be drained"
        );
        assert_eq!(
            media.media_type.kind(),
            Some(PreviewType::Images),
            "{media_type:?} is a moving picture, and a moving picture is a picture"
        );
        assert!(
            media.media_type.has_bubble_picture(),
            "{media_type:?} has a frame, and a frame is what a bubble draws"
        );
    }
}

#[test]
fn only_a_gif_with_a_second_frame_counts_as_one() {
    let folder = std::env::temp_dir().join("rhp-animated-probe-fixtures");
    std::fs::create_dir_all(&folder).expect("a fixture folder");

    let gif = folder.join("animation.gif");
    write_test_gif(&gif, 2);
    let still = folder.join("still.gif");
    write_test_gif(&still, 1);

    assert!(image_is_animated(&gif), "two frame blocks in the file");
    assert!(!image_is_animated(&still), "one frame block in the file");

    // The same file the loader sees: two frame blocks is what `load_animated_gif` accepts as an
    // animation, and the same count `image_is_animated` reads.
    let loaded = load_animated_gif(
        &gif,
        64,
        64,
        PreviewScale::Percent(100),
        Arc::new(AtomicBool::new(false)),
        0,
    )
    .expect("the two-frame file loads as an animation");
    assert_eq!(
        loaded.media_type.kind(),
        Some(PreviewType::Images),
        "it is a preview of the `Images` kind"
    );

    assert!(
        load_animated_gif(
            &still,
            64,
            64,
            PreviewScale::Percent(100),
            Arc::new(AtomicBool::new(false)),
            0,
        )
        .is_none(),
        "a single frame is not an animation, so the loader turns it down"
    );

    let _ = std::fs::remove_dir_all(&folder);
}
