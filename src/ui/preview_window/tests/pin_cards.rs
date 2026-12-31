use super::*;

// Stand-in for the machine's synchronous `WM_CAPTURECHANGED` re-entrancy on `ReleaseCapture`;
// shared with the tests about the roads a release ends.
// XREF: `src/ui/preview_window/tests/pin_input.rs::CapturingWindow`
use super::pin_input::CapturingWindow;

/// Test guard for `CONFIG.audio_scale` and `CONFIG.text_font_scale_percent`; restores both on
/// drop (panic-safe). Stands them so a test can show an audio card's font follows
/// `audio_scale` (`audio_font_scale_percent`) and ignores `text_font_scale_percent`.
/// XREF: guard pattern also in `src/ui/preview_window/tests/pin_volume.rs::PinLevels`.
struct CardFontSettings {
    audio_scale: PreviewScale,
    text_font_scale_percent: u32,
}

impl CardFontSettings {
    /// Stands `CONFIG.audio_scale` and `CONFIG.text_font_scale_percent`; returns the previous pair
    /// for `Drop`.
    fn stood_at(audio_scale: PreviewScale, text_font_scale_percent: u32) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = CardFontSettings {
            audio_scale: config.audio_scale,
            text_font_scale_percent: config.text_font_scale_percent,
        };
        config.audio_scale = audio_scale;
        config.text_font_scale_percent = text_font_scale_percent;

        was
    }

    /// Stands only `CONFIG.audio_scale`, leaving `text_font_scale_percent`; returns the previous
    /// pair for `Drop`.
    fn stood_the_share_at(audio_scale: PreviewScale) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = CardFontSettings {
            audio_scale: config.audio_scale,
            text_font_scale_percent: config.text_font_scale_percent,
        };
        config.audio_scale = audio_scale;

        was
    }
}

impl Drop for CardFontSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.audio_scale = self.audio_scale;
            config.text_font_scale_percent = self.text_font_scale_percent;
        }
    }
}

/// Test guard for `CONFIG.theme`: stands it and restores it on drop (panic-safe).
/// NOTE: theme and `audio_mark_offset_y` are re-read live by card repaints/relayouts
/// (`audio_options_of`); only the font scale share is pinned to `MediaData::audio_scale`.
struct CardThemeSettings {
    theme: TextTheme,
}

impl CardThemeSettings {
    /// Stands `CONFIG.theme`; returns the previous theme for `Drop`.
    fn stood_at(theme: TextTheme) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = CardThemeSettings {
            theme: config.theme,
        };
        config.theme = theme;

        was
    }
}

impl Drop for CardThemeSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.theme = self.theme;
        }
    }
}

/// Writes a 16-byte MP3 stub named `song.mp3` in the test's own temp subfolder and remembers it
/// in `audio_track::remember` as FFmpeg MP3, 44.1 kHz stereo, 192 kbit/s, 180.0 s: the probed
/// track a hover finds in the audio track cache. Caller removes the returned file.
/// UNIT: `rate` Hz, `bitrate` bit/s, `duration` seconds.
fn a_remembered_sound(folder: &str) -> PathBuf {
    let folder = std::env::temp_dir().join(folder);
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("song.mp3");
    std::fs::write(&path, b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00").expect("a file");
    audio_track::remember(
        &path,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("MP3".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(192_000),
            duration: Some(180.0),
        },
    );

    path
}

/// Every pin-end road (`Reason::{Closed, Asked, SwitchedOff, MediaGone, Hung}`) clears the
/// non-pin state through the single exit `end_pin` -> `end_pin_beside_the_state`. Covered here:
/// planner slot `PIN_JOBS.0`, bubble latches `PIN_BUBBLE_MOVED`/`PIN_BUBBLE_DRAG`, pending
/// `PIN_BOX_REQUEST`, static frame hold `PICTURE_HELD_ON_ITS_FRAME`.
/// WHY: state owned by other locks must not outlive a pin; a road that forgot one would leak
/// stale drag/box/hold state into the next pin.
#[test]
fn no_road_out_of_a_pin_leaves_what_it_left_behind_standing() {
    let _room = the_room_to_itself();

    for reason in [
        Reason::Closed,
        Reason::Asked,
        Reason::SwitchedOff,
        Reason::MediaGone,
        Reason::Hung,
    ] {
        install(PinnedPreview::for_test());
        PIN_BUBBLE_MOVED.store(true, Ordering::Release);
        // `PICTURE_HELD_ON_ITS_FRAME` is a process static, not a pin field, so only the pin end can
        // release it; left held, the next pin of the picture stays frozen (see
        // `hold_the_picture_on_its_frame`).
        hold_the_picture_on_its_frame(true);
        if let Ok(mut drag) = PIN_BUBBLE_DRAG.lock() {
            *drag = Some(((0, 0), (10, 10)));
        }
        if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
            *request = Some((0, 0, 10, 10));
        }
        assert!(
            queue_pin_job(PinJob::OpenWith {
                path: PathBuf::from("x")
            }),
            "a walk is queued for the pin going down"
        );

        end_pin(reason, &RecordedPinWindow::new(0x1000));

        assert!(
            PIN_JOBS.0.lock().ok().is_some_and(|jobs| jobs.is_none()),
            "{reason:?}: the queued walk is dropped with the pin it was worked out for"
        );
        assert!(
            !PIN_BUBBLE_MOVED.load(Ordering::Acquire),
            "{reason:?}: the bubble's drag latch does not outlive the pin"
        );
        assert!(
            PIN_BUBBLE_DRAG
                .lock()
                .ok()
                .is_some_and(|drag| drag.is_none()),
            "{reason:?}: nor the drag it was latched for"
        );
        assert!(
            PIN_BOX_REQUEST
                .lock()
                .ok()
                .is_some_and(|box_| box_.is_none()),
            "{reason:?}: nor the box a drag had left a window that is going away at"
        );
        assert!(
            !picture_is_held_on_its_frame(),
            "{reason:?}: nor a hold over the frame the picture was standing on — a pin closed \
             mid-drag would freeze the next pin of the file it was showing"
        );
    }
}

#[test]
fn a_pinned_windows_box_is_its_media_plus_the_room_its_chrome_needs() {
    let content = (100, 130, 500, 600);

    // Window box = media box + caption above + transport below; overlay kinds return media as is.
    // `content_box_of` is the inverse.
    assert_eq!(
        pinned_window_box_of(content, 96, false, false, pinned_caption_height(96, None)),
        (100, 100, 500, 600)
    );
    assert_eq!(
        pinned_window_box_of(content, 96, true, false, pinned_caption_height(96, None)),
        (100, 100, 500, 630)
    );
    assert_eq!(
        content_box_of(
            pinned_window_box_of(content, 96, true, false, pinned_caption_height(96, None)),
            96,
            true,
            false,
            pinned_caption_height(96, None),
            0
        ),
        content
    );

    // Overlay chrome (`overlay = true`): window box is the media box; no band room is taken.
    assert_eq!(
        pinned_window_box_of(content, 96, true, true, pinned_caption_height(96, None)),
        content
    );

    // `pinned_band_rows(height, caption, transport, overlay, playlist)`: non-overlay media band is
    // `(caption, height - caption - transport - playlist)`; overlay is `(0, height)`.
    assert_eq!(pinned_band_rows(500, 30, 30, false, 0), (30, 440));
    assert_eq!(pinned_band_rows(500, 30, 30, true, 0), (0, 500));

    // `pinned_room` insets the work area by caption + transport for non-overlay kinds; overlay
    // gets the whole work area.
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 800,
    };
    assert_eq!(
        pinned_room(bounds, 96, true, false, pinned_caption_height(96, None)).room(),
        (1000, 800 - 30 - 30)
    );
    assert_eq!(
        pinned_room(bounds, 96, true, true, pinned_caption_height(96, None)).room(),
        (1000, 800)
    );
}

/// `pinned_caption_height(dpi, Some(MediaType::Audio)) == 0`: a sound card is the whole window,
/// so no caption band (name + buttons + window-drag area) sits above it.
/// CONTRACT: every non-Audio kind and `None` keep the dpi-scaled caption height
/// (`PIN_CAPTION_PIXELS` logical px); window/band math below also holds with caption 0.
#[test]
fn a_sound_is_given_no_caption_above_its_card() {
    assert_eq!(
        pinned_caption_height(96, Some(MediaType::Audio)),
        0,
        "the card is the whole of a pinned sound's window"
    );

    // Every non-Audio kind (and None) returns the same caption height as None.
    for kind in [
        Some(MediaType::StaticImage),
        Some(MediaType::Text),
        Some(MediaType::Archive),
        Some(MediaType::NativeVideo),
        Some(MediaType::Video),
        None,
    ] {
        assert_eq!(
            pinned_caption_height(96, kind),
            pinned_caption_height(96, None),
            "{kind:?} keeps its caption where it was"
        );
    }

    // Round trip with caption 0: window box == media box, `content_box_of` returns it unchanged,
    // `pinned_band_rows(600, 0, 0, false, 0)` gives `(0, 600)` (whole window).
    let window = pinned_window_box_of((100, 100, 500, 600), 96, false, false, 0);
    assert_eq!(window, (100, 100, 500, 600));
    assert_eq!(content_box_of(window, 96, false, false, 0, 0), window);
    assert_eq!(pinned_band_rows(600, 0, 0, false, 0), (0, 600));

    // A picture's band starts below its caption: `(caption, 600 - caption)`.
    let caption = pinned_caption_height(96, None);
    assert_eq!(
        pinned_band_rows(600, caption, 0, false, 0),
        (caption, 600 - caption)
    );
}

/// `pinned_caption_height(dpi, Some(Audio)) == 0` reaches `pinned_caption_geometry` as
/// `height == 0`, so the `y < caption.height` caption arm in `pin_input::pinned_press_on` never
/// matches; presses above the card's rows are answered by the card (or playlist band).
#[test]
fn a_sound_with_no_caption_above_it_has_no_band_to_press_in() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();

    let mut pin = PinnedPreview {
        overlay: false,
        caption: pinned_caption_height(96, Some(MediaType::Audio)),
        content: (100, 100, 500, 300),
        ..PinnedPreview::for_test()
    };
    pin.chrome = PinChrome::always();
    stand_pin(Some(pin));

    let caption = pinned_caption_geometry().expect("a caption for a pin that is up");
    assert_eq!(caption.height, 0, "and nothing of one to be in");

    // `(0..caption.height)` is empty: no caption row exists, so `pinned_press_on`'s caption arm is
    // dead for this pin.
    assert!((0..caption.height).is_empty());

    stand_pin(previous_pin);
}

/// Centre of the card's Volume control in screen px:
/// `audio_preview::control_box(Volume, content width, dpi, current_audio_options(), true)` +
/// `window_box()` origin + media band top.
/// NOTE: `sound_pin()` has `audio_scale: None`, so `pinned_audio_options` == `current_audio_options`.
/// Used by the two hover tests below.
fn sound_pin_volume_button(pin: &PinnedPreview) -> (i32, i32) {
    let button = audio_preview::control_box(
        CardControl::Volume,
        (pin.content.2 - pin.content.0) as u32,
        pin.dpi,
        current_audio_options(),
        true,
    )
    .expect("a box on a card that carries its controls");
    let window = pin.window_box();
    let (top, _) = pinned_media_band_rows(pin);

    (
        window.0 + (button.left + button.right) / 2,
        window.1 + button.top + top,
    )
}

/// Pointer off a sound card clears `audio_hovered` and marks `AUDIO_CARD_DIRTY`: the card is a
/// media frame, not chrome, so `refresh_pin_chrome` returning true is not enough — the card's
/// own paint must be redone (`render_layered_preview` alone reuses the cached frame).
#[test]
fn a_hover_off_the_card_leaves_its_buttons_unlit() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    let (x, y) = sound_pin_volume_button(&pin);
    stand_pin(Some(pin));
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);

    let now = Instant::now();

    // Pointer arrives on the Volume button: `refresh_pin_chrome` returns true because card hover
    // changed (`pin_audio_hover_refresh`). GOTCHA: a sound pin has `hides_chrome == false`, so the
    // strip branch (`pin_chrome_near`) never runs for it.
    assert!(
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, now, Some((x, y))))
        }) == Some(true),
        "a pointer arriving on a button is a change worth a repaint"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_hovered)),
        Some(Some(CardControl::Volume)),
        "and the button it is on is what the card is painted from"
    );

    // Pointer off the card: hover clears, `refresh_pin_chrome` true and `AUDIO_CARD_DIRTY` set
    // (card paint, not chrome).
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    assert!(
        pin_state().and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, now, Some((-1000, -1000))))
        }) == Some(true),
        "which is a change worth a repaint"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the card's own paint is what has to be redone: it is a media frame, not chrome, so \
             `render_layered_preview` alone would redraw the old card"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_hovered)),
        Some(None),
        "and the button is left unlit under a pointer that has walked away"
    );

    stand_pin(previous_pin);
}

/// The facts line engages only under a pointer resting on it: `pin.audio_facts_rect` is stored
/// in card px (`note_audio_facts_rect`), and `pin_audio_facts_at` subtracts the media band top
/// (same transform as `pin_audio_control_at`). `audio_facts_hovered` drives
/// `audio_facts_line_engaged` -> `NameScroll::set_engaged`; leaving winds the line home.
#[test]
fn the_facts_line_is_engaged_by_a_pointer_on_its_own_row() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let mut pin = sound_pin();
    // Facts row in card px as `note_audio_facts_rect` stores it: `(left, top, right, bottom)`.
    pin.audio_facts_rect = Some((8, 24, 380, 40));
    let (top, _) = pinned_media_band_rows(&pin);
    let window = pin.window_box();
    let on_the_line = (window.0 + 100, window.1 + top + 30);

    assert!(
        pin_audio_facts_at(&pin, 100, top + 30),
        "a point on the row is taken to the card through the media band's own top"
    );
    assert!(
        !pin_audio_facts_at(&pin, 100, top + 60),
        "and the bar's own row below it is not the facts line"
    );

    stand_pin(Some(pin));
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);

    let now = Instant::now();
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, now, Some(on_the_line)))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_facts_hovered)),
        Some(true),
        "a pointer on the line is what engages the line's scroll"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the card is asked to be painted again, as much as a lit button does"
    );

    // Pointer off the line: `audio_facts_hovered` false -> `NameScroll::set_engaged(false)` walks
    // the marquee home to offset 0 (first fact).
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, now, Some((-1000, -1000))))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_facts_hovered)),
        Some(false),
        "a pointer that has walked away leaves the line to wind home"
    );

    stand_pin(previous_pin);
}

/// A pinned sound keeps its hover's box: the pinned card's controls (row buttons, window
/// buttons) fit inside the bar row (`src/text/audio_preview/page.rs::bar_row`,
/// `control_boxes`), so `audio_preview::measure` returns the same `(width, height)` for the
/// hover card and the pinned card, and `pinned_audio_card_box` gives the hover's box back.
#[test]
fn a_pin_of_a_sound_is_given_the_box_its_controls_fit_inside() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-sound-box");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("song.mp3");
    std::fs::write(&path, b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00").expect("a file");
    audio_track::remember(
        &path,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("MP3".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(192_000),
            duration: Some(180.0),
        },
    );

    let options = current_audio_options();
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let pinned = audio_card(
        &path,
        None,
        None,
        0,
        0,
        Some(CardChrome {
            detached: false,
            playing: false,
            volume: current_audio_volume(),
            hovered: None,
            pressed: None,
            window_buttons: false,
            always_on_top: true,
        }),
    )
    .expect("a card with its controls on it");
    let (hover_width, hover_height) =
        audio_preview::measure(&hover, 4096, 2160, 96, options).expect("a measured card");
    let (pinned_width, pinned_height) =
        audio_preview::measure(&pinned, 4096, 2160, 96, options).expect("a measured card");

    // Pinned card and hover card measure to the same box: controls are carved out of the bar row,
    // not added to the card's height.
    assert_eq!(
        (pinned_width, pinned_height),
        (hover_width, hover_height),
        "a pinned card is the card a hover's is: {pinned_width}x{pinned_height} against \
             {hover_width}x{hover_height}"
    );

    // Take-up re-measures the pinned card at the hover's room: `audio_box` measured the hover in
    // `audio_box_room(work_area, current_audio_scale(), dpi)` (`src/ui/preview_window/dimensions.rs`);
    // `pinned_audio_card_box` measures the pinned card in the same room at the share pinned from
    // `MediaData::audio_scale`.
    let room = audio_box_room(work_area_at(100, 100), current_audio_scale(), 96);
    let (room_width, room_height) =
        audio_preview::measure(&hover, room.width, room.height, 96, options)
            .expect("a measured card");
    let hover_box = (100, 100, 100 + room_width as i32, 100 + room_height as i32);
    let pin_box = pinned_audio_card_box(hover_box, &path, 96, current_audio_scale());
    assert_eq!(
        pin_box, hover_box,
        "a pin is given the very box its hover was given: {pin_box:?}"
    );

    let _ = std::fs::remove_file(&path);
}

/// Audio-card font follows `audio_scale` only: `audio_font_scale_percent` =
/// `DEFAULT_TEXT_FONT_SCALE_PERCENT` (125) * share / 0.10 (anchor `DEFAULT_AUDIO_SCALE`, 10%),
/// rounded; `text_font_scale_percent` (`Preview Settings → Text → Font Size`) is ignored.
/// CONTRACT: 5% -> 63, 25% -> 313 regardless of `text_font_scale_percent`.
#[test]
fn a_card_is_built_at_the_share_s_font_not_the_text_s() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_at(PreviewScale::Percent(5), 200);

    assert_eq!(
        current_audio_options().font_scale_percent,
        63,
        "a 5% card is built at 63%, whatever the text font size is"
    );

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.audio_scale = PreviewScale::Percent(25);
    }
    assert_eq!(
        current_audio_options().font_scale_percent,
        313,
        "a 25% card is built at 313%"
    );
}

/// Take-up redraws the card at the pinned box: `relayout_pinned_media(..., TakeUp)` ->
/// `MediaData::relayout_audio_card` renders `CURRENT_MEDIA` at the box's `(width, height)`, so
/// the frame matches the window given it rather than keeping the hover's frame size.
#[test]
fn a_taken_up_sound_lays_its_card_out_again_for_the_box_it_is_given() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-sound-relayout");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("song.mp3");
    std::fs::write(&path, b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00").expect("a file");
    audio_track::remember(
        &path,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("MP3".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(192_000),
            duration: Some(180.0),
        },
    );

    // Hover card in `CURRENT_MEDIA` at its measured size: the frame a pin inherits until relayout.
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let (width, height) = audio_preview::measure(&hover, 4096, 2160, 96, current_audio_options())
        .expect("a measured card");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }

    // Pin box set to the hover's measured box; asserted equal to `pin.content` below.
    let mut pin = sound_pin();
    pin.content = (100, 100, 100 + width as i32, 100 + height as i32);
    let content = pin.content;
    assert_eq!(
        (content.3 - content.1) as u32,
        height,
        "and the box a pin is given is as tall as a hover's: {} against {height}",
        content.3 - content.1
    );
    assert_eq!(
        (content.2 - content.0) as u32,
        width,
        "and as wide: {} against {width}",
        content.2 - content.0
    );

    // `AudioCardClock` as the loop hands it over: player position (`started`/`from`/`paused`),
    // marquee offsets, dpi and the `CardChrome` controls snapshot. `chrome` is written inline
    // because `pinned_audio_chrome` reads the standing pin (`PIN_STATE`), not this local one.
    relayout_pinned_media(
        &path,
        content,
        96,
        Some(AudioCardClock {
            started: None,
            from: 0.0,
            paused: None,
            name_offset: 0,
            facts_offset: 0,
            dpi: 96,
            chrome: Some(CardChrome {
                detached: false,
                playing: false,
                volume: 40,
                hovered: None,
                pressed: None,
                window_buttons: false,
                always_on_top: true,
            }),
        }),
        PinRelayoutRoad::TakeUp,
    );

    let frame = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref()?.frames.first().map(|frame| frame.width))
        .expect("a frame in the media slot");
    assert_eq!(
        frame,
        (content.2 - content.0) as u32,
        "the card is drawn into the pin's own box rather than the hover's"
    );

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// A repaint of a card on screen keeps its font share: `MediaData::audio_scale` is captured at
/// `load_audio_card`, and `refresh_audio_card` paints with `audio_options_of(scale)` (font from
/// that share; theme and `audio_mark_offset_y` re-read live from `CONFIG`). An Audio Scaling
/// change reaches the next hover/pin only, never a frame already on screen.
#[test]
fn a_repaint_keeps_the_frame_it_was_painted_at() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let path = a_remembered_sound("rust-hover-preview-pin-sound-repaint");

    // Hover card loaded at the anchor share: `load_audio_card` records
    // `audio_scale: Some(current_audio_scale())` — the frame's first painting.
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let painted_with = current_audio_scale();
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let (width, height) =
        audio_preview::measure(&hover, 4096, 2160, 96, audio_options_of(painted_with))
            .expect("a measured card");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }
    let mut media = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|mut media| media.take())
        .expect("a card in the media slot");

    // Config moves to another share (25%).
    drop(_settings);
    let _moved = CardFontSettings::stood_the_share_at(PreviewScale::Percent(25));

    // Clock-and-bar repaint (`refresh_audio_card`) with the clock/chrome/offsets the loop passes.
    let chrome = Some(CardChrome {
        detached: false,
        playing: false,
        volume: 40,
        hovered: None,
        pressed: None,
        window_buttons: true,
        always_on_top: true,
    });
    assert!(
        media.refresh_audio_card(&path, Some(67.0), Some(180.0), 96, 0, 0, chrome, 0.0),
        "the card is repainted"
    );

    // Expected frame: same box and pixels as a render of the same card at
    // `audio_options_of(painted_with)` (anchor font + live theme/mark offset). Equality proves the
    // repaint kept the anchor share, not the moved 25% share.
    let frame = media.frames.first().expect("a frame").clone();
    assert_eq!(
        (frame.width, frame.height),
        (width, height),
        "the repainted frame keeps the box it was painted at"
    );
    let card = audio_card(&path, Some(67.0), Some(180.0), 0, 0, chrome).expect("a card");
    let (pixels, ..) =
        audio_preview::render(&card, width, height, 96, audio_options_of(painted_with))
            .expect("a painted card");
    assert_eq!(
        frame.pixels, pixels,
        "the repaint painted at the share the frame was painted at"
    );

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// A pin answers its controls at the font share it was taken up at (`pin.audio_scale`, copied
/// from `MediaData::audio_scale`): `pinned_audio_options` keeps that share's
/// `font_scale_percent` while theme/mark offset stay live, so press hit-testing
/// (`pin_audio_control_at`), the window-button band (`pin_audio_window_buttons_at`) and volume
/// popup geometry (`pinned_audio_volume_popup`) follow the drawn layout after `CONFIG.audio_scale`
/// moves. A walk is a fresh take-up over freshly loaded media (`load_audio_card`), so it picks
/// up the new share.
#[test]
fn a_pin_answers_its_controls_at_the_share_it_was_taken_up_at() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let path = a_remembered_sound("rust-hover-preview-pin-sound-take-up");
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // Hover card at the anchor share loaded into `CURRENT_MEDIA`; `load_audio_card` stores
    // `audio_scale: Some(anchor)`, which `take_up_pinned_window` copies to `pin.audio_scale`.
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let (width, height) = audio_preview::measure(&hover, 4096, 2160, 96, current_audio_options())
        .expect("a measured card");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }
    let pin = take_up_pinned_window(&path, (100, 100, 100 + width as i32, 100 + height as i32));
    let anchor = current_audio_scale();

    // Config moves to 25%.
    drop(_settings);
    let _moved = CardFontSettings::stood_the_share_at(PreviewScale::Percent(25));

    // Volume button box at anchor options; a press at its centre (window coords = card + band top)
    // is answered against the drawn layout, not the 25% config.
    let button = audio_preview::control_box(
        CardControl::Volume,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        audio_options_of(anchor),
        true,
    )
    .expect("a box on a card that carries its controls");
    let (top, _) = pinned_media_band_rows(&pin);
    assert_eq!(
        pin_audio_control_at(
            &pin,
            (button.left + button.right) / 2,
            (button.top + button.bottom) / 2 + top,
        ),
        Some(CardControl::Volume),
        "the press is answered against the layout the card is drawn in"
    );

    // Window-button band from anchor options: `x` is the AlwaysOnTop button's centre; `band - 1`
    // satisfies `y < window_button_band`, `band` is one row past it.
    let band = audio_preview::window_button_band(pin.dpi, audio_options_of(anchor));
    let on_a_button = audio_preview::control_box(
        CardControl::AlwaysOnTop,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        audio_options_of(anchor),
        true,
    )
    .expect("a box on a card that carries its controls");
    let x = (on_a_button.left + on_a_button.right) / 2;
    assert!(
        pin_audio_window_buttons_at(&pin, x, band - 1),
        "a hand at a button's own column and in the anchor's band is a hand near the buttons"
    );
    assert!(
        !pin_audio_window_buttons_at(&pin, x, band),
        "while a hand one row below it is a hand past the buttons"
    );

    // Volume popup hangs off the anchor's Volume box (`pinned_audio_volume_button` uses
    // `pinned_audio_options`), not off where the moved share would put the button.
    let popup = pinned_audio_volume_popup(&pin).expect("a popup over the card's own button");
    let expected = pin_chrome::volume_popup_from_button(
        RECT {
            top: button.top + top,
            ..button
        },
        pin.window_size().0,
        pin.dpi,
    );
    assert_eq!(
        popup.panel, expected.panel,
        "the popup's panel is hung off the button as the card drew it"
    );
    assert_eq!(popup.track, expected.track, "and its groove with it");

    // Walk: `CURRENT_MEDIA` reloaded at the moved share, `take_up_pinned_window` again -> new
    // `pin.audio_scale`; controls then answer at the new share's layout.
    stand_pin(Some(pin));
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }
    let walked = take_up_pinned_window(&path, (100, 100, 100 + width as i32, 100 + height as i32));
    let moved = current_audio_scale();
    let walked_button = audio_preview::control_box(
        CardControl::Volume,
        (walked.content.2 - walked.content.0).max(1) as u32,
        walked.dpi,
        audio_options_of(moved),
        true,
    )
    .expect("a box on a card that carries its controls");
    let (walked_top, _) = pinned_media_band_rows(&walked);
    assert_eq!(
        pin_audio_control_at(
            &walked,
            (walked_button.left + walked_button.right) / 2,
            (walked_button.top + walked_button.bottom) / 2 + walked_top,
        ),
        Some(CardControl::Volume),
        "a fresh take-up asks the configuration, so the walk gets the new share"
    );

    stand_pin(previous_pin);
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// A repaint follows the live theme: `audio_options_of(scale)` re-reads `CONFIG.theme` (and
/// `audio_mark_offset_y`) on every paint while the font share stays pinned to
/// `MediaData::audio_scale`. A theme change restyles a card on screen; an Audio Scaling change
/// does not resize it.
#[test]
fn a_repaint_still_follows_the_theme_setting() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let path = a_remembered_sound("rust-hover-preview-pin-sound-theme");

    // First painting at the anchor share.
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let painted_with = current_audio_scale();
    let painted_theme = current_audio_theme();
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let (width, height) =
        audio_preview::measure(&hover, 4096, 2160, 96, audio_options_of(painted_with))
            .expect("a measured card");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }
    let mut media = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|mut media| media.take())
        .expect("a card in the media slot");

    // Share moves to 25% and theme is set to the opposite of the painted one (Dark <-> Light;
    // Custom -> Dark), so the repaint has a new theme to follow.
    drop(_settings);
    let _moved = CardFontSettings::stood_the_share_at(PreviewScale::Percent(25));
    let opposite = match painted_theme {
        TextTheme::Dark => TextTheme::Light,
        TextTheme::Light | TextTheme::Custom(_) => TextTheme::Dark,
    };
    let _theme = CardThemeSettings::stood_at(opposite);
    assert_ne!(
        current_audio_theme(),
        painted_theme,
        "the theme is stood where the card was not painted with"
    );

    let chrome = Some(CardChrome {
        detached: false,
        playing: false,
        volume: 40,
        hovered: None,
        pressed: None,
        window_buttons: true,
        always_on_top: true,
    });
    assert!(
        media.refresh_audio_card(&path, Some(67.0), Some(180.0), 96, 0, 0, chrome, 0.0),
        "the card is repainted"
    );

    // Expected pixels: render at `audio_options_of(painted_with)` = live (opposite) theme + anchor
    // font. A render at the moved 25% font or the painted theme would differ, so equality proves
    // the repaint followed the theme and kept the font share.
    let frame = media.frames.first().expect("a frame").clone();
    let card = audio_card(&path, Some(67.0), Some(180.0), 0, 0, chrome).expect("a card");
    let (pixels, ..) =
        audio_preview::render(&card, width, height, 96, audio_options_of(painted_with))
            .expect("a painted card");
    assert_eq!(
        frame.pixels, pixels,
        "the repaint painted the configuration's theme over the remembered font"
    );

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// A pin taken up after Audio Scaling moves keeps the hover's size:
/// `take_up_pinned_window_with_facts` re-measures the card at `MediaData::audio_scale` (the
/// frame's painted share), not `current_audio_scale()`, so the pinning window is not resized by
/// the moved config; its controls answer at that same pinned share.
#[test]
fn a_pin_taken_up_after_a_change_keeps_the_hovers_size() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let path = a_remembered_sound("rust-hover-preview-pin-sound-take-up-size");
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // Hover card loaded at anchor; hover box measured at the anchor in `audio_box_room`.
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let anchor = current_audio_scale();
    let room = audio_box_room(work_area_at(100, 100), anchor, 96);
    let (hover_width, hover_height) = audio_preview::measure(
        &hover,
        room.width,
        room.height,
        96,
        audio_options_of(anchor),
    )
    .expect("a measured card");
    let hover_box = (
        100,
        100,
        100 + hover_width as i32,
        100 + hover_height as i32,
    );
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, hover_width, hover_height, 96);
    }

    // Config moves to 25%; the hover is pinned over `hover_box` at the anchor.
    drop(_settings);
    let _moved = CardFontSettings::stood_the_share_at(PreviewScale::Percent(25));
    let pin = take_up_pinned_window(&path, hover_box);

    // Measure at the moved share gives a different box (`moved_box != hover_box`); the pin's
    // `content` equals `hover_box`.
    let moved_room = audio_box_room(work_area_at(100, 100), current_audio_scale(), 96);
    let (moved_width, moved_height) = audio_preview::measure(
        &hover,
        moved_room.width,
        moved_room.height,
        96,
        audio_options_of(current_audio_scale()),
    )
    .expect("a measured card");
    let moved_box = (
        100,
        100,
        100 + moved_width as i32,
        100 + moved_height as i32,
    );
    let pin_box = pin.content;
    assert_ne!(
        moved_box, hover_box,
        "the moved share names a different box: {moved_box:?} against {hover_box:?}"
    );
    assert_eq!(
        pin_box, hover_box,
        "a pin is given the very box its hover was given: {pin_box:?}"
    );
    assert_ne!(
        pin.content, moved_box,
        "the pin's window is not resized to the box the moved share names"
    );

    // Volume button at anchor options; a press at its centre maps to `CardControl::Volume`.
    let button = audio_preview::control_box(
        CardControl::Volume,
        (pin.content.2 - pin.content.0).max(1) as u32,
        pin.dpi,
        audio_options_of(anchor),
        true,
    )
    .expect("a box on a card that carries its controls");
    let (top, _) = pinned_media_band_rows(&pin);
    assert_eq!(
        pin_audio_control_at(
            &pin,
            (button.left + button.right) / 2,
            (button.top + button.bottom) / 2 + top,
        ),
        Some(CardControl::Volume),
        "the press is answered against the layout the card is drawn in"
    );

    stand_pin(previous_pin);
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// Relayout of a card on screen (maximize/resize) keeps the share its frame was painted at:
/// `relayout_audio_card` renders the new box with `audio_options_of(self.audio_scale)`, not
/// `current_audio_scale()`. The window box changes; the card's font share stays.
#[test]
fn a_relayout_of_a_card_on_screen_keeps_the_share_it_was_painted_at() {
    let _room = the_room_to_itself();
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let path = a_remembered_sound("rust-hover-preview-pin-sound-relayout-share");

    // First painting at the anchor share.
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let anchor = current_audio_scale();
    let hover = audio_card(&path, None, None, 0, 0, None).expect("a card");
    let (width, height) = audio_preview::measure(&hover, 4096, 2160, 96, audio_options_of(anchor))
        .expect("a measured card");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, width, height, 96);
    }
    let mut media = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|mut media| media.take())
        .expect("a card in the media slot");

    // Config moves to 25%.
    drop(_settings);
    let _moved = CardFontSettings::stood_the_share_at(PreviewScale::Percent(25));

    // Relayout to a different box (`width + 120`, `height + 60`) with the loop's clock snapshot.
    let chrome = Some(CardChrome {
        detached: false,
        playing: false,
        volume: 40,
        hovered: None,
        pressed: None,
        window_buttons: true,
        always_on_top: true,
    });
    let size = (width + 120, height + 60);
    assert!(
        media.relayout_audio_card(
            &path,
            AudioCardClock {
                started: None,
                from: 0.0,
                paused: None,
                name_offset: 0,
                facts_offset: 0,
                dpi: 96,
                chrome,
            },
            Some(67.0),
            Some(180.0),
            size,
        ),
        "the card is laid out again"
    );

    // Expected frame: render into `size` at `audio_options_of(anchor)` (live theme + anchor font),
    // not the moved share's font; pixel equality proves the relayout kept the share.
    let frame = media.frames.first().expect("a frame").clone();
    assert_eq!(
        (frame.width, frame.height),
        size,
        "the relaid-out frame fills the box it was given"
    );
    let card = audio_card(&path, Some(67.0), Some(180.0), 0, 0, chrome).expect("a card");
    let (pixels, ..) = audio_preview::render(&card, size.0, size.1, 96, audio_options_of(anchor))
        .expect("a painted card");
    assert_eq!(
        frame.pixels, pixels,
        "the relayout painted at the share the frame was painted at"
    );

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    let _ = std::fs::remove_file(&path);
}

/// Test guard for `CONFIG.pin_mode_audio_playlist_always_open`
/// (`Preview Settings → Audio → Pin Mode → Playlist → Always Open Playlist`): restores on drop.
/// The row gates `pin_playlist::open_for_the_card` at `pin_window::install` for sound cards only.
struct AlwaysOpenPlaylist(bool);

impl AlwaysOpenPlaylist {
    fn stood_at(always_open: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = AlwaysOpenPlaylist(config.pin_mode_audio_playlist_always_open);
        config.pin_mode_audio_playlist_always_open = always_open;

        was
    }
}

impl Drop for AlwaysOpenPlaylist {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pin_mode_audio_playlist_always_open = self.0;
        }
    }
}

/// A band under a pinned sound grows `window_box()` downward and leaves `pin.content` alone:
/// band top == card height, media band stays `(0, card height)` (no card stretch), and `toggle`
/// marks `DIRTY` so the tick owes a repaint on open (grow) and close (shrink).
/// NOTE: `OPEN`/`HEIGHT` are session statics, not pin fields; the test toggles the band down
/// before ending.
#[test]
fn a_band_under_a_card_grows_the_window_and_leaves_the_card_alone() {
    let _room = the_room_to_itself();

    let _always_open = AlwaysOpenPlaylist::stood_at(false);
    let pin = sound_pin();
    assert_eq!(
        pin_playlist::playlist_rows(&pin),
        0,
        "a band is down until a hand opens one"
    );
    assert_eq!(pin.window_box(), pin.content);

    pin_playlist::toggle(&pin);
    let (band_top, band_height) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");

    assert!(
        pin_playlist::the_tick_is_owed_a_repaint(),
        "a band opened is a box the window has to be given, so the tick owes the paint that gives it"
    );

    assert!(
        band_height > 0,
        "a band opened on a display is a band with a height"
    );
    assert_eq!(
        band_top,
        pin.content.3 - pin.content.1,
        "it begins at the card's own bottom edge, counted in the window's own rows, so nothing of \
         the card moves for it"
    );
    assert_eq!(
        pin.window_box(),
        (
            pin.content.0,
            pin.content.1,
            pin.content.2,
            pin.content.3 + band_height
        ),
        "the window is the card's box grown downward and no other way"
    );
    assert_eq!(
        (pin.content.2 - pin.content.0, pin.content.3 - pin.content.1),
        (400, 200),
        "and the card's own box is the one it was taken up with"
    );

    // Media band is only the card's rows: `pinned_band_rows` subtracts `playlist_rows`, keeping
    // `compose_media_into_band` from stretching the card into band rows.
    let (top, rows) = pinned_media_band_rows(&pin);
    assert_eq!(
        top, 0,
        "the card still begins at the window's own first row"
    );
    assert_eq!(rows, 200, "and it is still as tall as the card is");

    pin_playlist::toggle(&pin);
    assert_eq!(
        pin.window_box(),
        pin.content,
        "and closing it puts the window back to the card's box"
    );
    assert!(
        pin_playlist::the_tick_is_owed_a_repaint(),
        "and a box given back is owed a paint as much as one given: the band is down, and the \
         window it grew is the size it grew to until a paint says otherwise"
    );
}

/// `Always Open Playlist` on: `pin_window::install` -> `pin_playlist::open_for_the_card` opens the
/// band on a sound take-up (height > 0, no press). A band closed by hand stays closed until the
/// next take-up; a take-up with the row off opens nothing.
#[test]
fn always_open_playlist_gives_a_sound_its_band_at_the_take_up() {
    let _room = the_room_to_itself();
    let _always_open = AlwaysOpenPlaylist::stood_at(true);

    let previous_pin = take_pin_for_a_test();
    install(sound_pin());

    assert!(
        pin_playlist::the_band_is_open(),
        "a band is opened for the sound the pin came up on"
    );
    let band = pin_state()
        .and_then(|pinned| pinned.pin().and_then(pin_playlist::pin_playlist_band))
        .expect("the band the take-up opened");
    assert!(
        band.1 > 0,
        "and it is a band with a height, which is what grows the window"
    );

    let pin = take_pin_for_a_test().expect("the pin the test stood up");
    pin_playlist::toggle(&pin);
    assert!(
        !pin_playlist::the_band_is_open(),
        "a band the hand puts away is down until the card is taken up again"
    );

    let _closed = AlwaysOpenPlaylist::stood_at(false);
    install(sound_pin());
    assert!(
        !pin_playlist::the_band_is_open(),
        "and a take-up with the row off opens nothing"
    );

    stand_pin(previous_pin);
}

/// Moving a banded window reads content back through
/// `content_box_of(carried, dpi, transport_bar, overlay, caption, band)`: band rows come off the
/// window, so the card keeps its size and only moves. Treating band rows as content would grow
/// the card and window by a band on every drag.
/// INVARIANT: `pinned_window_box_of(content, ...) + band == carried`.
#[test]
fn a_move_over_a_band_leaves_the_card_the_box_it_had() {
    let _room = the_room_to_itself();

    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let (_, band) = pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");

    // Window carried +100 px right, +200 px down.
    let window = pin.window_box();
    let carried = (
        window.0 + 100,
        window.1 + 200,
        window.2 + 100,
        window.3 + 200,
    );
    let content = content_box_of(
        carried,
        pin.dpi,
        pin.transport_bar,
        pin.overlay,
        pin.caption,
        band,
    );

    assert_eq!(
        (content.2 - content.0, content.3 - content.1),
        (pin.content.2 - pin.content.0, pin.content.3 - pin.content.1),
        "the card was given a size by a drag that only changed its place"
    );
    assert_eq!(
        (content.0 - pin.content.0, content.1 - pin.content.1),
        (100, 200),
        "and it was carried where the hand carried it"
    );

    // Round trip: `pinned_window_box_of(content, ...)` + band rows == the carried window.
    let measured = pinned_window_box_of(
        content,
        pin.dpi,
        pin.transport_bar,
        pin.overlay,
        pin.caption,
    );
    assert_eq!(
        (measured.0, measured.1, measured.2, measured.3 + band),
        carried,
        "the window measured from the card it was read back from is not the window the drag left"
    );

    pin_playlist::toggle(&pin);
}

/// A press the band took is answered by the next release once, then the flag is spent:
/// `pin_playlist::release` consumes `pressed` (`std::mem::take`) and returns false when it was
/// clear. A leftover `pressed` would make later releases (card drag/seek/caption) answer as the
/// band's; only `resizing`/`thumb`/`selecting` release capture.
#[test]
fn a_press_the_band_took_is_given_back_by_the_release_that_follows_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let (band_top, band_height) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    stand_pin(Some(pin));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band owes a paint for the rows it just built"
    );

    // Press inside band row 0: local y = `row_height(1.0) / 2 + 12` = 34, past the 10 px `rows_top`
    // pad and inside row 0 (10..54 at 96 dpi).
    let row = band_top + pin_chrome::playlist_row_height(1.0) / 2 + 12;
    assert!(row < band_top + band_height, "a row inside the band");
    assert!(
        unsafe { pin_playlist::press(HWND::default(), 100, row, false) },
        "a press on a row is the band's"
    );

    // First release is the band's and consumes `pressed`; a second release with no press behind it
    // returns false (the window's).
    assert!(
        unsafe { pin_playlist::release(HWND::default()) },
        "the release of a press the band took is the band's"
    );
    assert!(
        !unsafe { pin_playlist::release(HWND::default()) },
        "and a release with no press behind it is the window's"
    );

    // Close the band (session `OPEN`) before restoring the previous pin.
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Tick hover in the band: `pin_playlist_hover_refresh(pin, hwnd, cursor)` maps the screen cursor
/// through the live window (`pin_input::the_point_in_the_window`) and `hover_at_the_band`
/// subtracts the band's `top` once, so a pointer at window row `band_top + row_height/2` names
/// band row 0. A marquee exists only for names wider than the name column (`name_travel`).
#[test]
fn a_pointer_in_the_band_is_a_row_of_the_band() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let mut pin = sound_pin();
    // Overflowing file name (unique to this test) so row 0 gets a marquee.
    pin.path = PathBuf::from(
        "a mixdown of a very long name indeed, and one no column of a band holds.mp3",
    );
    pin_playlist::toggle(&pin);
    let (band_top, _) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let window = pin.window_box();
    let row = pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0) / 2;
    // Suite window placed at `window_box()`: the tick reads rows from the real client rect, not
    // from arithmetic on the pin's projected box (`pin_input::the_point_in_the_window`).
    let hwnd = unsafe {
        a_window_of_the_suite(WINDOW_EX_STYLE::default(), w!("STATIC"), WS_POPUP, window)
    };
    stand_pin(Some(pin));
    pin_playlist::refresh_the_rows();

    // Screen point inside band row 0 (client y = band_top + row_height/2).
    let cursor = Some((window.0 + 40, window.1 + band_top + row));
    let asked = |cursor| {
        pin_state()
            .and_then(|pinned| {
                pinned
                    .pin()
                    .map(|pin| pin_playlist::pin_playlist_hover_refresh(pin, hwnd, cursor))
            })
            .expect("the pin the test stood up")
    };

    assert!(asked(cursor), "a row the pointer has come to is a change");
    let (hovered, _, scroll) = pin_playlist::the_band_in_hand().expect("the band's own rows");
    assert_eq!(
        hovered,
        Some(scroll),
        "the pointer in the band's first row is on the row the band draws first"
    );
    // `set_the_marquee` creates a marquee only for names that overflow (`name_travel` is `Some`
    // only when travel > 0), so a marquee row is a name wider than the band.
    assert!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .any(|(row, _)| *row == scroll),
        "and the name the hand is on is one of the names the band carries"
    );
    assert!(!asked(cursor), "the same row again is no change");

    // SAFETY: `hwnd` is this test's suite window (`a_window_of_the_suite`); this is its teardown.
    unsafe { put_away_a_window_of_the_suite(hwnd) };
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Both pointer roads must name the same band row: move (`pin_playlist::hover`, client coords)
/// and tick (`pin_playlist::pin_playlist_hover_refresh`, screen cursor mapped by
/// `pin_input::the_point_in_the_window`) both go through `hover_at_the_band`, which subtracts
/// the band's `top` once. GOTCHA: counting rows from the window's own top clears the row the
/// move named, stopping marquee travel on a hovered/shown row.
#[test]
fn a_row_the_hand_is_on_survives_the_tick_that_reads_the_pointer() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let mut pin = sound_pin();
    // Overflowing name unique to this test so the hovered row gets a marquee.
    pin.path =
        PathBuf::from("a mixdown long enough that no column of a band holds the whole of it.mp3");
    pin_playlist::toggle(&pin);
    let (band_top, _) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let window = pin.window_box();
    let row = pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0) / 2;
    let hwnd = unsafe {
        a_window_of_the_suite(WINDOW_EX_STYLE::default(), w!("STATIC"), WS_POPUP, window)
    };
    stand_pin(Some(pin));
    pin_playlist::refresh_the_rows();

    assert!(
        unsafe { pin_playlist::hover(40, band_top + row) },
        "a row a hand has come to is a change"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(Some(0)),
        "the move says the hand is on the band's own first row"
    );
    assert!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .any(|(row, offset)| *row == 0 && *offset == 0),
        "and that is the row the name is set up for, held at its resting place"
    );

    // Tick reads the same client row back from its screen point: no change, hovered stays Some(0).
    let at = |at| {
        pin_state()
            .and_then(|pinned| {
                pinned
                    .pin()
                    .map(|pin| pin_playlist::pin_playlist_hover_refresh(pin, hwnd, at))
            })
            .expect("the pin the test stood up")
    };
    assert!(
        !at(Some(client_to_screen(hwnd, 40, band_top + row))),
        "the tick's pointer is the row the move already named"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(Some(0)),
        "so the row the hand is on is still the row it was"
    );
    assert!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .any(|(row, _)| *row == 0),
        "and the name the tick has to carry is still on it"
    );

    // Tick past `NAME_HOLD`: `the_tick_is_owed_a_repaint` advances the marquee on row 0 (offset > 0).
    std::thread::sleep(audio_preview::NAME_HOLD + std::time::Duration::from_millis(60));
    pin_playlist::the_tick_is_owed_a_repaint();
    let offset = pin_playlist::the_marquees_in_hand()
        .into_iter()
        .find(|(row, _)| *row == 0)
        .map(|(_, offset)| offset)
        .expect("the name still marqueed on the row the hand is on");
    assert!(offset > 0, "and it has moved along it");

    // Pointer left the window -> no row (`hovered = None`), but the marquee on row 0 stays: row 0
    // is also `showing`, and `set_the_marquee` travels `[hovered, picked, showing, named]`, so a
    // showing row stays engaged.
    assert!(
        at(Some((window.0 - 10, window.1 + band_top + row))),
        "a pointer beside the window is on nothing of it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(None),
        "the row the hand has left is no row at all"
    );
    assert!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .any(|(row, _)| *row == 0),
        "and the name it left behind is still the band's to carry"
    );

    // SAFETY: `hwnd` is this test's suite window (`a_window_of_the_suite`); this is its teardown.
    unsafe { put_away_a_window_of_the_suite(hwnd) };
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Tick hover reads rows from the window's live client rect, not from `pin.window_box()`: at
/// 144% DPI (`pin.dpi = 144`) the window can stand at a different screen origin than the
/// projected box (test places it +213/+307). Move and tick must still name the same row.
#[test]
fn a_row_the_hand_is_on_is_a_row_of_the_window_at_any_scale() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let mut pin = sound_pin();
    pin.dpi = 144;
    pin.caption = pinned_caption_height(144, Some(MediaType::Audio));
    pin.path = PathBuf::from(
        "a third mixdown, whose name no column of a band holds and no other test names.mp3",
    );
    pin_playlist::toggle(&pin);
    let (band_top, _) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let row = pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0) / 2;

    // Suite window at the pin's size but offset from `window_box()` (+213, +307): the tick must
    // map through the window itself (`pin_input::the_point_in_the_window`), not the projected box.
    let window = pin.window_box();
    let (width, height) = pin.window_size();
    let stands_at = (
        window.0 + 213,
        window.1 + 307,
        window.0 + 213 + width,
        window.1 + 307 + height,
    );
    assert_ne!(
        stands_at.1, window.1,
        "the window is not where the box says"
    );
    let hwnd = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            stands_at,
        )
    };
    stand_pin(Some(pin));
    pin_playlist::refresh_the_rows();

    assert!(
        unsafe { pin_playlist::hover(40, band_top + row) },
        "a row a hand has come to is a change"
    );
    let carried = pin_playlist::the_marquees_in_hand();
    assert_eq!(
        carried.iter().map(|(row, _)| *row).collect::<Vec<_>>(),
        vec![0],
        "the name is set up for the row the move named, at 144%"
    );

    // Same client point taken to screen and back through `the_point_in_the_window`: row 0, no
    // change.
    let at = |at| {
        pin_state()
            .and_then(|pinned| {
                pinned
                    .pin()
                    .map(|pin| pin_playlist::pin_playlist_hover_refresh(pin, hwnd, at))
            })
            .expect("the pin the test stood up")
    };
    assert!(
        !at(Some(client_to_screen(hwnd, 40, band_top + row))),
        "the tick's pointer is the row the move already named"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(Some(0)),
        "so the row the hand is on is still the row it was, at 144%"
    );
    assert_eq!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .map(|(row, _)| *row)
            .collect::<Vec<_>>(),
        vec![0],
        "and the name the tick has to carry is still on it"
    );

    std::thread::sleep(audio_preview::NAME_HOLD + std::time::Duration::from_millis(60));
    pin_playlist::the_tick_is_owed_a_repaint();
    let offset = pin_playlist::the_marquees_in_hand()
        .into_iter()
        .find(|(row, _)| *row == 0)
        .map(|(_, offset)| offset)
        .expect("the name still marqueed on the row the hand is on");
    assert!(offset > 0, "and it has moved along it");

    // SAFETY: `hwnd` is this test's suite window (`a_window_of_the_suite`); this is its teardown.
    unsafe { put_away_a_window_of_the_suite(hwnd) };
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// A released marquee walks home smoothly instead of jumping to 0: `set_the_marquee` calls
/// `NameScroll::set_engaged(false)`, and `NameScroll::advance` then moves monotonically toward
/// 0 with holds ignored until `moves()` is false (dropped from `marquees`).
/// NOTE: the travelled row must be neither `showing` nor `picked` — those stay engaged whatever
/// the hand does; only a purely hovered row is released.
#[test]
fn a_name_the_band_lets_go_of_parks_before_it_stops() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of three sounds for a name that parks");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("a second mixdown of a name so long that no column of any band in this suite holds the whole of it.mp3"),
        folder.join("a third mixdown.mp3"),
    ];

    // Pin stands on sounds[0] (showing = row 0), walk = the three sounds; hovering row 1 (the
    // long name) targets a row that is neither showing nor picked.
    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    let (band_top, _) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let row_height = pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    // Band row 1 (local y = row_height + row_height/2 = 66, rows_top 10): the only overflowing name.
    assert!(
        unsafe { pin_playlist::hover(40, band_top + row_height + row_height / 2) },
        "a row a hand has come to is a change"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(Some(1)),
        "the hand is on the band's second row"
    );
    assert_eq!(
        pin_playlist::the_marquees_in_hand()
            .iter()
            .map(|(row, _)| *row)
            .collect::<Vec<_>>(),
        vec![1],
        "and its name is the one name the band carries"
    );

    // Tick past `NAME_HOLD` moves the marquee along row 1 (offset > 0).
    std::thread::sleep(audio_preview::NAME_HOLD + std::time::Duration::from_millis(60));
    pin_playlist::the_tick_is_owed_a_repaint();
    let carried = pin_playlist::the_marquees_in_hand()
        .into_iter()
        .find(|(row, _)| *row == 1)
        .map(|(_, offset)| offset)
        .expect("the name still carried on the row the hand is on");
    assert!(carried > 0, "and it has moved along the row");

    // Hand leaves the band (`hover(40, band_top - 1)` -> local -1 = no row): `hovered` clears; the
    // row-1 marquee stays at `carried` and is released by `set_the_marquee` (engaged false).
    assert!(
        unsafe { pin_playlist::hover(40, band_top - 1) },
        "a hand above the band is on no row of it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(None),
        "so the band has no row the hand is on"
    );
    assert_eq!(
        pin_playlist::the_marquees_in_hand(),
        vec![(1, carried)],
        "and the name it left behind is still where it stood"
    );

    std::thread::sleep(std::time::Duration::from_millis(30));
    pin_playlist::the_tick_is_owed_a_repaint();
    let homeward = pin_playlist::the_marquees_in_hand()
        .into_iter()
        .find(|(row, _)| *row == 1)
        .map(|(_, offset)| offset)
        .expect("the name is on its way home rather than given up where it stood");
    assert!(homeward < carried, "and it has walked back towards home");
    assert!(homeward > 0, "and it is not home yet");

    // Band down before restoring the previous pin.
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// `Return` (`PinCommand::PlayRow`) in a pinned sound card plays the band's picked row:
/// `pin_playlist::play_the_pick` -> `show_pinned_file` -> `PreviewMessage::PinUpdate`.
/// CONTRACT: no band, or band with no `picked` row -> `play_the_pick` false -> no `PinUpdate`;
/// `pin_geometry::pin_command_request` then falls through to `open_the_pinned_file` when
/// `pin_open_includes_plain_enter()` (default open key `enter`), else no-op.
#[test]
fn a_return_plays_the_row_a_sounds_band_has_picked() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds for the return key");
    let sounds = [folder.join("a.mp3"), folder.join("b.mp3")];

    // Walk of two files showing sounds[0]; picking row 1 asks for a file other than the pinned one.
    let pin = sound_pin();
    let mut standing = sound_pin();
    standing.path = sounds[0].clone();
    stand_pin(Some(standing));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    // `CURRENT_MEDIA` stood with an Audio entry: `pin_command_request` ends the pin with
    // `Reason::MediaGone` when `pin_media_is_alive` finds no media in the slot.
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(40, 24);
        media.media_type = MediaType::Audio;
        *slot = Some(media);
    }

    // Test's own preview channel in `PREVIEW_SENDER`; `note_the_pin_file_in_flight(None)` clears the
    // in-flight gate in `show_pinned_file` so the pick is not dropped as a duplicate.
    let (sender, answers) = channel();
    let previous_sender = PREVIEW_SENDER
        .lock()
        .ok()
        .and_then(|mut held| held.replace(sender));
    note_the_pin_file_in_flight(None);

    // One `Return`: `ask_pin(PinCommand::PlayRow)` + `pin_command_request` (the loop's own drain).
    let a_return = || {
        ask_pin(PinCommand::PlayRow);
        let mut request = None;
        unsafe {
            pin_command_request(
                HWND(0x1000 as *mut _),
                &mut request,
                &mut None,
                &mut None,
                &mut 0.0,
                &mut None,
                false,
                None,
            );
        }
        assert!(
            request.is_none(),
            "a row played is not a box asked for and not a pin taken down"
        );
        answers.try_recv()
    };

    // Band down -> `play_the_pick` false whatever stale pick remains.
    assert!(
        a_return().is_err(),
        "a `Return` with no band up asks for no file"
    );

    // Band up with `picked == None` -> false.
    pin_playlist::toggle(&pin);
    // `toggle` sends `PreviewMessage::PinWalkAgain`; discard it — it is not the key's answer.
    let _ = answers.try_recv();
    assert!(
        a_return().is_err(),
        "and one with no row picked asks for none either"
    );

    // Hover row 0, then `step_the_pick(1)`: starts from `showing` (row 0) -> position 1 ->
    // `picked = Some(1)` (sounds[1]). Band top is read via `pin_state()` before `pin_playlist::hover`
    // (`the_band_of_the_pin` takes and drops `PIN_STATE` itself).
    let band_top = pin_state()
        .and_then(|pinned| pinned.pin().and_then(pin_playlist::pin_playlist_band))
        .expect("the band")
        .0;
    let _ = unsafe { pin_playlist::hover(40, band_top + pin_chrome::playlist_row_height(1.0) / 2) };
    assert!(
        pin_playlist::step_the_pick(1),
        "the band takes the arrow over it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(Some(1)),
        "and the row it picked is the second of the walk"
    );
    let asked = a_return();

    pin_playlist::toggle(&pin);
    if let Ok(mut held) = PREVIEW_SENDER.lock() {
        *held = previous_sender;
    }
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    stand_pin(previous_pin);

    assert!(
        matches!(asked, Ok(PreviewMessage::PinUpdate(ref path)) if *path == sounds[1]),
        "the key asks the pin for the file of the row it has picked"
    );
}

/// Band open narrows a sound's walk: `pin_playlist::toggle` sends `PreviewMessage::PinWalkAgain`
/// and the loop calls `pin_walk::ask_the_walk_again` (step 0). With the band open
/// `pin_navigation::nav_mode_for(Audio, ..., true)` forces `PinNavFileTypes::Category` (sounds
/// only); closed it uses `config.pin_nav_audio`. Both answers keep `at == from` (the pinned file),
/// so nothing the pin shows moves; `pin_walk_synced_its_playlist` copies the order onto the held
/// walk and `refresh_the_rows` rebuilds the band's rows.
#[test]
fn a_band_turned_over_asks_the_walk_behind_it_again() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    // Own folder: a walk is read off disk; a sound with a picture beside it distinguishes Category
    // (sounds only) from All (folder end to end).
    let folder = std::env::temp_dir().join("rust-hover-preview-band-asks-the-walk");
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");
    for file in ["a.mp3", "b.mp3", "a.png"] {
        std::fs::write(folder.join(file), vec![0u8; 8]).expect("a file a test can write");
    }
    let sound = folder.join("a.mp3");
    let picture = folder.join("a.png");

    // `pin_nav_audio = All` (band closed): walk is the folder end to end, picture included.
    let was = {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = (
            config.pin_nav_audio,
            config.pin_nav_image,
            config.pin_mode_audio_shuffle,
        );
        config.pin_nav_audio = PinNavFileTypes::All;
        config.pin_nav_image = PinNavFileTypes::Category;
        config.pin_mode_audio_shuffle = false;
        was
    };
    let mut standing = sound_pin();
    standing.path = sound.clone();
    stand_pin(Some(standing));
    let full = match answer_pin_job(&PinJob::Walk {
        at: sound.clone(),
        step: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
        config: Box::new(CONFIG.lock().expect("the configuration").clone()),
        session: None,
        to_the_end: None,
    }) {
        Some(PinPlanned::Walk(walk)) => walk,
        _ => panic!("a walk is always answered"),
    };
    assert!(
        full.order.contains(&picture),
        "under `All` the walk is the folder end to end: {:?}",
        full.order
    );
    stand_pin_walk(Some(full.clone()));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows it has a walk for"
    );

    // Test's own preview channel in `PREVIEW_SENDER`: `pin_playlist::toggle` sends
    // `PreviewMessage::PinWalkAgain` through `crate::app::seam::send_preview`.
    let (sender, asked) = channel();
    let previous_sender = PREVIEW_SENDER
        .lock()
        .ok()
        .and_then(|mut held| held.replace(sender));

    // Band up: `toggle` sends `PinWalkAgain`; `ask_the_walk_again` queues `PinJob::Walk { step: 0 }`.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(
        matches!(asked.try_recv(), Ok(PreviewMessage::PinWalkAgain)),
        "a band opened is the walk behind it asked again, with no press to ask it"
    );
    ask_the_walk_again();
    let job = PIN_JOBS
        .0
        .lock()
        .expect("the pin's job slot")
        .take()
        .expect("the walk the band asked for");
    assert!(
        matches!(&job, PinJob::Walk { step, ..
} if *step == 0),
        "and it asks for the walk's order rather than for a step along it"
    );
    let Some(PinPlanned::Walk(audio_only)) = answer_pin_job(&job) else {
        panic!("a walk is always answered")
    };
    assert_eq!(
        audio_only.at, sound,
        "a walk with no step asked for stands where it asked from, so nothing the pin shows moves"
    );
    assert!(
        audio_only
            .order
            .iter()
            .all(|path| path.extension().is_some_and(|ext| ext == "mp3")),
        "the band's own walk is the folder's sounds: {:?}",
        audio_only.order
    );
    // Loop's handling (`PreviewMessage::PinAnswered`): `pin_walk_synced_its_playlist` copies the
    // order onto the held walk; `refresh_the_rows` rebuilds rows -> true (order moved).
    pin_walk_synced_its_playlist(&audio_only);
    assert!(
        pin_playlist::refresh_the_rows(),
        "and the rows banded are the rows of a walk that moved"
    );
    assert_eq!(
        pin_state().and_then(|state| state.walk().map(|walk| walk.order.clone())),
        Some(audio_only.order.clone()),
        "which is the audio-only walk the band asked for"
    );

    // Band down: same road restores the configured order (`full.order`), still at the same file.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(
        matches!(asked.try_recv(), Ok(PreviewMessage::PinWalkAgain)),
        "a band put down asks the walk again too"
    );
    ask_the_walk_again();
    let job = PIN_JOBS
        .0
        .lock()
        .expect("the pin's job slot")
        .take()
        .expect("the walk the band asked for");
    let Some(PinPlanned::Walk(restored)) = answer_pin_job(&job) else {
        panic!("a walk is always answered")
    };
    assert_eq!(
        restored.order, full.order,
        "a band put down gives back the order the setting asks for"
    );
    assert_eq!(
        restored.at, sound,
        "and the pin is still standing on the file it was showing"
    );
    pin_walk_synced_its_playlist(&restored);
    assert!(
        pin_playlist::refresh_the_rows(),
        "and the rows the band is owed are the folder's again"
    );

    if let Ok(mut held) = PREVIEW_SENDER.lock() {
        *held = previous_sender;
    }
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_nav_audio = was.0;
        config.pin_nav_image = was.1;
        config.pin_mode_audio_shuffle = was.2;
    }
    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(previous_pin);
}

/// A band opened over a pin with no walk draws the walk's whole order, not the single
/// `vec![pin.path]` fallback: `ask_the_walk_again` answers step 0 / `direction == 0` /
/// `to_the_end: None`, and `pin_walk_synced_its_playlist` stores the whole walk when the pin holds
/// none. The first `step: 1` (`Next`) then steps that stored playlist (`session: Some(held)`)
/// instead of spawning a second order from the folder.
/// NOTE: shuffle is on because the spawned playlist is built around the pinned file (its head);
/// a press-time spawn would be a second shuffled draw.
#[test]
fn a_band_opened_over_a_pin_that_holds_no_walk_is_the_playlist_the_first_press_steps() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = std::env::temp_dir().join("rust-hover-preview-band-spawns-the-playlist");
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");
    for file in ["a.mp3", "b.mp3", "c.mp3", "a.png"] {
        std::fs::write(folder.join(file), vec![0u8; 8]).expect("a file a test can write");
    }
    let sound = folder.join("a.mp3");

    let was = {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = (config.pin_nav_audio, config.pin_mode_audio_shuffle);
        // `pin_nav_audio = All` with band closed would be the folder end to end (pictures included);
        // band-open Category gives sounds only, so the answer shows which mode was used.
        config.pin_nav_audio = PinNavFileTypes::All;
        config.pin_mode_audio_shuffle = true;
        was
    };

    let mut standing = sound_pin();
    standing.path = sound.clone();
    stand_pin(Some(standing));
    assert!(
        pin_state()
            .and_then(|state| state.walk().cloned())
            .is_none(),
        "a pin nothing has stepped holds no walk"
    );

    // Band up: toggle sends `PinWalkAgain`; `ask_the_walk_again` asks step 0 (order only).
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    ask_the_walk_again();
    let job = PIN_JOBS
        .0
        .lock()
        .expect("the pin's job slot")
        .take()
        .expect("the walk the band asked for");
    let Some(PinPlanned::Walk(spawned)) = answer_pin_job(&job) else {
        panic!("a walk is always answered")
    };
    assert_eq!(
        spawned.at, sound,
        "a walk with no step asked stands where it asked from"
    );
    assert_eq!(
        spawned.order.first(),
        Some(&sound),
        "the playlist is built around the file the pin is showing: {:?}",
        spawned.order
    );
    assert_eq!(
        spawned.order.len(),
        3,
        "and it is the folder's sounds: {:?}",
        spawned.order
    );
    assert!(
        spawned.shuffle,
        "the setting the playlist is drawn by was stood on"
    );

    // `pin_walk_synced_its_playlist` stores the whole answered walk on a pin that holds none; rows
    // rebuild from it.
    pin_walk_synced_its_playlist(&spawned);
    let held = pin_state()
        .and_then(|state| state.walk().cloned())
        .expect("the playlist the band asked for is the pin's own");
    assert_eq!(
        held.order, spawned.order,
        "the order the band has is the order the pin holds"
    );
    assert!(held.shuffle, "and the shuffle it was drawn by");
    assert!(
        pin_playlist::refresh_the_rows(),
        "the rows banded are the rows of the playlist that landed"
    );

    // First `Next` (`step: 1` with `session: Some(held)`): planner steps the stored order -> same
    // order, `at == order[1]` (file after the pinned one).
    let stepped = match answer_pin_job(&PinJob::Walk {
        at: sound.clone(),
        step: 1,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
        config: Box::new(CONFIG.lock().expect("the configuration").clone()),
        session: Some(Box::new(held)),
        to_the_end: None,
    }) {
        Some(PinPlanned::Walk(walk)) => walk,
        _ => panic!("a walk is always answered"),
    };
    assert_eq!(
        stepped.order, spawned.order,
        "the press walks the order the band was drawing"
    );
    assert_eq!(
        Some(stepped.at),
        spawned.order.get(1).cloned(),
        "and it lands on the file after the one the pin was standing on"
    );

    // Band down, restore config, folder and previous pin.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_nav_audio = was.0;
        config.pin_mode_audio_shuffle = was.1;
    }
    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(previous_pin);
}

/// `pin_walk::ask_the_bands_playlist` asks the walk for its order only when the band is open, the
/// pin shows a sound card (`pin_shows_an_audio_card`) and holds no walk. An existing walk is the
/// playlist already; a non-sound card has no band; a closed band draws its order on the press
/// that steps it.
#[test]
fn a_pin_that_comes_up_under_a_band_asks_the_walk_for_its_playlist() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = std::env::temp_dir().join("rust-hover-preview-band-asks-for-the-playlist");
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");
    for file in ["a.mp3", "b.mp3"] {
        std::fs::write(folder.join(file), vec![0u8; 8]).expect("a file a test can write");
    }
    let sound = folder.join("a.mp3");

    let mut opened = sound_pin();
    opened.path = sound.clone();
    stand_pin(Some(opened));
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    let _ = PIN_JOBS.0.lock().expect("the pin's job slot").take();

    // Fresh pin over one with band open: `install` carries no walk (old pin had none) -> held walk
    // None; `ask_the_bands_playlist` queues `PinJob::Walk { step: 0 }`.
    let mut standing = sound_pin();
    standing.path = sound.clone();
    stand_pin(Some(standing));
    ask_the_bands_playlist();
    assert!(
        matches!(
            PIN_JOBS.0.lock().expect("the pin's job slot").as_ref(),
            Some(PinJob::Walk { step: 0, .. })
        ),
        "a band already up is the walk behind the pin asked for its order"
    );
    let _ = PIN_JOBS.0.lock().expect("the pin's job slot").take();

    // Pin holding a walk (`stand_pin_walk`): `ask_the_bands_playlist` does nothing (no second order).
    stand_pin_walk(Some(PinStep {
        at: sound.clone(),
        from: sound.clone(),
        direction: 1,
        to_the_end: None,
        order: vec![sound.clone(), folder.join("b.mp3")],
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    ask_the_bands_playlist();
    assert!(
        PIN_JOBS.0.lock().expect("the pin's job slot").is_none(),
        "a pin that holds a walk asks for nothing"
    );

    // Non-sound card (`overlay_pin`, `pin_shows_an_audio_card` false): no ask even with `OPEN` true.
    stand_pin(Some(overlay_pin((100, 100, 500, 300), PinChrome::always())));
    ask_the_bands_playlist();
    assert!(
        PIN_JOBS.0.lock().expect("the pin's job slot").is_none(),
        "a band is drawn under a sound's card and nothing else"
    );

    // Band closed (toggled down): no ask; the closed-band order comes from the press's own walk ask.
    let mut standing = sound_pin();
    standing.path = sound.clone();
    stand_pin(Some(standing));
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    let _ = PIN_JOBS.0.lock().expect("the pin's job slot").take();
    ask_the_bands_playlist();
    assert!(
        PIN_JOBS.0.lock().expect("the pin's job slot").is_none(),
        "a band that is down asks the walk for nothing"
    );

    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(previous_pin);
}

/// `pin_playlist::the_row_a_band_opens_on(rows, showing, visible)` =
/// `showing.saturating_sub(visible / 2).min(rows.saturating_sub(visible))`: centres `showing`
/// where both sides have room, clamps to 0 / max at the ends and when all rows fit.
#[test]
fn the_camera_of_a_band_opens_on_the_file_the_pin_came_up_on() {
    // 10 visible rows: scroll = showing - 5, clamped to [0, rows - 10]: 20 -> 15, 0/4 -> 0,
    // 39/38 -> 30; a 6-row list fits -> 0.
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(40, 20, 10),
        15,
        "the file in the middle of the list is drawn in the middle of the band"
    );
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(40, 0, 10),
        0,
        "the first file of the list is the band's first row, with nothing forced above it"
    );
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(40, 4, 10),
        0,
        "a file in the first half is the band's first row rather than a row above the list"
    );
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(40, 39, 10),
        30,
        "the last file of the list is the band's last row, with nothing forced below it"
    );
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(40, 38, 10),
        30,
        "a file in the last half is clamped to the last page rather than a row past the list"
    );
    assert_eq!(
        pin_playlist::the_row_a_band_opens_on(6, 3, 10),
        0,
        "a list that fits whole is a band with nothing to scroll, wherever the file is on it"
    );
}

/// Opening a band over a deep folder parks the camera on the pin's row: after
/// `pin_walk_synced_its_playlist` + `refresh_the_rows` (`moved` -> `park_the_showing_row`),
/// scroll == `the_row_a_band_opens_on(SOUNDS, showing, visible)`; closing and reopening the band
/// parks on it again after a wheel moved the scroll.
#[test]
fn a_band_drawn_over_a_walk_parks_its_camera_on_the_row_the_pin_is_showing() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let folder = std::env::temp_dir().join("rust-hover-preview-band-parks-its-camera");
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a folder a test can write to");

    // 40 sounds: more than a band's `visible` rows at any scale, so scrolling is required.
    const SOUNDS: usize = 40;
    for index in 0..SOUNDS {
        std::fs::write(folder.join(format!("{index:02}.mp3")), vec![0u8; 8])
            .expect("a file a test can write");
    }
    let deep = folder.join(format!("{:02}.mp3", SOUNDS / 2));

    let was = {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = config.pin_mode_audio_shuffle;
        // Shuffle off so the row of `deep` is the folder's own order, not a draw.
        config.pin_mode_audio_shuffle = false;
        was
    };

    let mut standing = sound_pin();
    standing.path = deep.clone();
    stand_pin(Some(standing));

    // Band up, walk order asked (`ask_the_walk_again`), playlist stored on the walk-less pin
    // (`pin_walk_synced_its_playlist`) and rows rebuilt.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    ask_the_walk_again();
    let job = PIN_JOBS
        .0
        .lock()
        .expect("the pin's job slot")
        .take()
        .expect("the walk the band asked for");
    let Some(PinPlanned::Walk(spawned)) = answer_pin_job(&job) else {
        panic!("a walk is always answered")
    };
    let showing = spawned
        .order
        .iter()
        .position(|file| *file == deep)
        .expect("the file the pin is showing is on its own walk");
    pin_walk_synced_its_playlist(&spawned);
    assert!(
        pin_playlist::refresh_the_rows(),
        "the rows banded are the rows of the playlist that landed"
    );

    // Visible rows computed from `pin_chrome::playlist_layout` at this display's band height.
    let visible = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let (width, _) = pin.window_size();
            Some(
                pin_chrome::playlist_layout(
                    width,
                    pin_playlist::playlist_band_height(pin),
                    pin.dpi as f32 / 96.0,
                    0,
                )
                .visible
                .max(0) as usize,
            )
        })
        .expect("a pin up");
    assert!(
        visible > 0 && visible < SOUNDS,
        "a band of {visible} rows draws part of a {SOUNDS}-row playlist"
    );

    let opened_on = pin_playlist::the_row_a_band_opens_on(SOUNDS, showing, visible);
    let scroll = pin_playlist::the_band_in_hand()
        .expect("the band's own state")
        .2;
    assert_eq!(
        scroll, opened_on,
        "the band opens on the file the pin is showing"
    );
    assert!(
        scroll > 0,
        "a file in the middle of the folder is not left at the top of the band, but at {scroll}"
    );

    // Wheel -1200 (10 notches down; rows = notches * 3 / 120) moves scroll past `opened_on`; close +
    // reopen re-parks on the showing row.
    assert!(
        pin_playlist::step_the_notches_for_a_test(-1200),
        "a wheel over the band is the band's"
    );
    assert!(
        pin_playlist::the_band_in_hand()
            .expect("the band's own state")
            .2
            > opened_on,
        "a wheel over the band carries the camera off the pin's own row"
    );
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert_eq!(
        pin_playlist::the_band_in_hand()
            .expect("the band's own state")
            .2,
        opened_on,
        "a band reopened is a band opened on the file the pin is showing"
    );

    // Band down, restore shuffle and previous pin.
    pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_shuffle = was;
    }
    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(previous_pin);
}

/// Band edges are the window's own first/last `EDGE_PIXELS` rows and drag height only (the card
/// never resizes). `the_edge_is_the_cards` exempts the Top edge where the card's four window
/// buttons stand (`pin_audio_window_buttons_at`), so the border cannot swallow Close. A
/// bottom-edge drag grows the band to whole rows (`snapped_playlist_height`); `pin.content` stays.
#[test]
fn the_bands_edges_drag_the_height_and_the_cards_buttons_keep_their_rows() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let (band_top, band_height) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let width = pin.window_size().0;
    let card = pin.content;
    stand_pin(Some(pin));
    // `THE_PLAYLIST` persists between tests; reconcile rows for this pin before pressing.
    pin_playlist::refresh_the_rows();

    // Bottom edge = last rows of the window (`band_top + band_height - 1`); top edge = first rows
    // (`(4, 1)` is away from the card's buttons at the right).
    assert_eq!(
        pin_playlist::edge_at(width / 2, band_top + band_height - 1),
        Some(pin_chrome::PlaylistEdge::Bottom)
    );
    assert_eq!(
        pin_playlist::edge_at(4, 1),
        Some(pin_chrome::PlaylistEdge::Top),
        "the window's first rows are its top edge, away from the card's own buttons"
    );

    // Card window buttons own the first rows at their columns: first x where
    // `pin_audio_window_buttons_at(pin, x, 1)` is true; `edge_at` returns None there.
    let buttons = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            (0..width)
                .find(|x| pin_audio_window_buttons_at(pin, *x, 1))
                .map(|x| (x, pin_audio_window_buttons_at(pin, x, 1)))
        })
        .expect("the card's own window buttons, which a card always carries");
    assert!(buttons.1, "the button column the test found");
    assert_eq!(
        pin_playlist::edge_at(buttons.0, 1),
        None,
        "the band's top edge took the rows the card's window buttons stand on"
    );

    // Press on the bottom edge + drag 40 px down: band resize gesture, card content unchanged.
    let edge = band_top + band_height - 1;
    assert!(
        unsafe { pin_playlist::press(HWND::default(), width / 2, edge, false) },
        "a press on the band's bottom edge is the band's"
    );
    assert!(
        unsafe { pin_playlist::drag(HWND::default(), width / 2, edge + 40) },
        "and the drag that follows it is the band's too"
    );
    // Height snaps to whole rows + 2*pad (`snapped_playlist_height`): 40 px travel -> nearest row
    // multiple (44 at 96 dpi), within row/2 of the travel.
    let grew =
        pin_playlist::pin_playlist_band(pin_state().expect("the pin").pin().expect("the pin"))
            .expect("the band")
            .1
            - band_height;
    let row = pin_chrome::playlist_row_height(1.0);
    assert!(
        grew > 0 && grew % row == 0 && (grew - 40).abs() <= row / 2,
        "the bottom edge's drag did not grow the band by the rows the travel asked for: {grew}"
    );
    assert_eq!(
        pin_state()
            .expect("the pin")
            .pin()
            .expect("the pin")
            .content,
        card,
        "and the card moved for a drag of the band's bottom edge"
    );
    assert!(unsafe { pin_playlist::release(HWND::default()) });

    // Band down before restoring the previous pin.
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// A pinned sound's window is the card's box (`window_box() == content`) and the media band
/// starts at row 0: no caption (`pinned_caption_height(Audio) == 0`) and no transport strip.
/// INVARIANT: every `audio_preview::control_box` lies inside `window_size()`, and
/// `pin_audio_control_at` at its centre returns that control; `bar_share_at` on the Seek box
/// returns a 0..=1 share. A caption above or a window shorter than the card would push the
/// card's rows outside the window and leave the bar answering nothing.
#[test]
fn a_pinned_sounds_bar_is_answered_from_the_card_and_not_from_below_it() {
    let _room = the_room_to_itself();

    // Share stood at the anchor (10%) so the control layout is the anchor's whatever the machine is
    // configured to; restored on drop. `sound_pin()` is the fixed 400x200 box.
    let _settings = CardFontSettings::stood_the_share_at(DEFAULT_AUDIO_SCALE);

    let pin = sound_pin();

    // Window == content: caption 0, transport false.
    assert_eq!(pin.window_box(), pin.content);
    let (width, height) = pin.window_size();
    let (top, _) = pinned_media_band_rows(&pin);
    assert_eq!(
        top, 0,
        "and the card is drawn from the window's own first row"
    );

    // Card coords == window coords because the media band top is 0 (`pinned_media_band_rows`).
    for control in [
        CardControl::Previous,
        CardControl::Play,
        CardControl::Next,
        CardControl::Seek,
        CardControl::Volume,
    ] {
        let rect = audio_preview::control_box(
            control,
            (pin.content.2 - pin.content.0) as u32,
            pin.dpi,
            current_audio_options(),
            true,
        )
        .expect("a box on a card that carries its controls");

        assert!(
            rect.bottom <= height && rect.right <= width,
            "{control:?} at {rect:?} against a window of {width}x{height}"
        );
        assert_eq!(
            pin_audio_control_at(
                &pin,
                (rect.left + rect.right) / 2,
                (rect.top + rect.bottom) / 2
            ),
            Some(control),
            "and the middle of {control:?} is on {control:?}"
        );
    }

    // Seek box: `bar_share_at` at its centre returns Some share in 0..=1 (the bar spans the file).
    let bar = audio_preview::control_box(
        CardControl::Seek,
        (pin.content.2 - pin.content.0) as u32,
        pin.dpi,
        current_audio_options(),
        true,
    )
    .expect("a bar");
    let share = audio_preview::bar_share_at(
        (bar.left + bar.right) / 2,
        (bar.top + bar.bottom) / 2,
        (pin.content.2 - pin.content.0) as u32,
        pin.dpi,
        current_audio_options(),
        true,
    )
    .expect("a share of the file under a press on the bar");

    assert!(
        (0.0..=1.0).contains(&share),
        "the middle of the bar is the middle of the file, and not {share}"
    );
}

/// `pin_audio_hover_refresh` returns true and marks `AUDIO_CARD_DIRTY` when the hovered control,
/// window-button band or facts line changes; the same pointer twice -> false, no dirty.
/// WHY the flag: a bare window repaint reuses the cached card frame (old button wash); the loop
/// must repaint the card itself.
#[test]
fn the_card_asks_to_be_repainted_when_its_hover_changes() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    let (x, y) = sound_pin_volume_button(&pin);
    stand_pin(Some(pin));

    let now = Instant::now();

    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some((x, y))))
    });
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "a change of the card's hover is a change of the card"
    );
    assert_eq!(
        changed,
        Some(true),
        "and the tick owes the window a repaint as well"
    );

    // Same pointer again: unchanged -> false and no `AUDIO_CARD_DIRTY` (no repaint on the 250 ms
    // `AUDIO_CARD_REPAINT` cadence).
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some((x, y))))
    });
    assert_eq!(
        changed,
        Some(false),
        "the same answer twice is not a change"
    );
    assert!(
        !AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and nothing is asked of the card"
    );

    // `cursor = None` (pin summoned with no pointer near): hover refresh returns false and marks
    // nothing. `PinChrome::on_arrival` is test-only timed strips; `pin_audio_hover_refresh` never
    // reads `chrome` (and `for_test`'s `PinFrame::Shaped` is not an audio card).
    let mut arrived = PinnedPreview::for_test();
    arrived.chrome = PinChrome::on_arrival(now);
    arrived.hides_chrome = true;
    arrived.overlay = false;
    assert!(!pin_audio_hover_refresh(&mut arrived, None));

    stand_pin(previous_pin);
}

/// A sound card has no transport strip, no caption and is not framed:
/// `pin_transport_kind(Audio) == false`, `pin_hides_chrome(Audio, _, _) == false` (so
/// `pin_overlay_chrome` is false: band kind) and `pin_frame(Audio, _) == PinFrame::None`.
/// CONTRACT: `pin_shows_an_audio_card` gates every sound-card question on
/// `!collapsed && !transport_bar && !overlay && frame == PinFrame::None`.
#[test]
fn a_sound_has_no_transport_strip_and_no_caption() {
    // Videos are overlay kinds: media-engine `NativeVideo` (frames drawn in this window) and
    // external-player `Video` (mpv/ffplay window kept behind the pin while any strip shows).
    // `pin_hides_chrome` is true for both, false for `None`.
    assert!(pin_transport_kind(Some(MediaType::NativeVideo)));
    assert!(pin_hides_chrome(Some(MediaType::NativeVideo), false, true));
    assert!(pin_transport_kind(Some(MediaType::Video)));
    assert!(pin_hides_chrome(Some(MediaType::Video), false, true));
    assert!(!pin_hides_chrome(None, false, true));

    assert!(
        !pin_transport_kind(Some(MediaType::Audio)),
        "a sound's controls are the card's, drawn on the card's own row"
    );
    assert!(
        !pin_hides_chrome(Some(MediaType::Audio), false, true),
        "and it is given no caption to hide, so its chrome never comes or goes"
    );

    // Sound card is its own size: `pin_frame(Some(Audio), _) == PinFrame::None`.
    assert_eq!(pin_frame(Some(MediaType::Audio), true), PinFrame::None);
    assert!(!pin_overlay_chrome(Some(MediaType::Audio), false, true));

    // `pin_shows_an_audio_card(&sound_pin())` true (not collapsed, no transport, no overlay,
    // `PinFrame::None`); `overlay_pin` is overlay + Shaped -> false.
    assert!(pin_shows_an_audio_card(&sound_pin()));
    assert!(!pin_shows_an_audio_card(&overlay_pin(
        (100, 100, 500, 300),
        PinChrome::always()
    )));
}

#[test]
fn the_chrome_is_drawn_over_the_media_of_the_kinds_this_app_draws_itself() {
    // Overlay kinds (chrome painted over media, `pin_overlay_chrome` true regardless of
    // `page_runs`): app-drawn pictures StaticImage/Dds/AnimatedGif/Design/Vector and both videos
    // (NativeVideo, Video). All are `PinFrame::Shaped`.
    for kind in [
        MediaType::StaticImage,
        MediaType::Dds,
        MediaType::AnimatedGif,
        MediaType::Design,
        MediaType::Vector,
        MediaType::NativeVideo,
        MediaType::Video,
    ] {
        assert!(pin_overlay_chrome(Some(kind), false, true), "{kind:?}");
        assert!(pin_overlay_chrome(Some(kind), true, true), "{kind:?}");
    }

    // Band kinds (`pin_overlay_chrome` false regardless of `page_runs`): Text and Archive
    // (`PinFrame::Free`), Audio (`PinFrame::None`); chrome stays in strips around the media.
    for kind in [MediaType::Text, MediaType::Archive, MediaType::Audio] {
        assert!(!pin_overlay_chrome(Some(kind), false, true), "{kind:?}");
        assert!(!pin_overlay_chrome(Some(kind), true, true), "{kind:?}");
    }
    // PDF is mode-dependent (`pin_frame(Pdf, document_is_full)`): Full Mode -> Free and the band is
    // Chromium's live viewer -> overlay false (strips around it); Preview Mode -> Shaped raster
    // page -> overlay true. `page_runs` is ignored for non-engine kinds.
    assert!(
        !pin_overlay_chrome(Some(MediaType::Pdf), false, true),
        "a Full Mode PDF's band is Chromium's viewer"
    );
    assert!(
        !pin_overlay_chrome(Some(MediaType::Pdf), true, true),
        "and its chrome is in strips whether page_runs says so or not"
    );
    assert!(
        pin_overlay_chrome(Some(MediaType::Pdf), false, false),
        "a Preview Mode PDF is a shaped raster page with its chrome drawn over it"
    );
    assert!(
        pin_overlay_chrome(Some(MediaType::Pdf), true, false),
        "and page_runs changes nothing for a kind the browser does not draw"
    );
    for kind in [MediaType::EngineSvg, MediaType::EngineFont] {
        assert!(
            pin_overlay_chrome(Some(kind), false, true),
            "{kind:?} is a picture the pin draws through the Shell's thumbnail"
        );
        assert!(
            !pin_overlay_chrome(Some(kind), true, true),
            "{kind:?} is also a page of HTML, which runs and holds the band itself"
        );
    }

    assert!(!pin_overlay_chrome(None, false, true));
    assert!(!pin_overlay_chrome(None, true, true));
}

/// Caption popup: `the_caption_rides_in_a_popup(overlay, hides_chrome, kind)` is true only for
/// `EngineSvg`/`EngineFont` with both flags true (= non-running page drawn as a Shell/DWM
/// thumbnail over the pin's content and child windows, so the caption must be a top-level owned
/// popup). `the_popup_band` mirrors always-on-top (`HWND_TOPMOST`/`HWND_NOTOPMOST`, never
/// `HWND_TOP`: owned windows do not inherit the owner's band); `the_pin_can_show_it` =
/// `!minimized && visible`.
/// XREF: `src/ui/preview_window/pin_chrome_strips.rs::{the_caption_rides_in_a_popup, the_popup_band, the_pin_can_show_it}`
#[test]
fn the_caption_popup_rides_with_the_pin_and_only_for_a_page_the_shell_composes() {
    // Band mirrors always-on-top either way; never `HWND_TOP`.
    assert_eq!(pin_chrome_strips::the_popup_band(true), HWND_TOPMOST);
    assert_eq!(pin_chrome_strips::the_popup_band(false), HWND_NOTOPMOST);

    assert!(pin_chrome_strips::the_pin_can_show_it(false, true));
    assert!(
        !pin_chrome_strips::the_pin_can_show_it(true, true),
        "minimized"
    );
    assert!(
        !pin_chrome_strips::the_pin_can_show_it(false, false),
        "hidden"
    );

    // Every other kind (and None) stays on the child strip regardless of the two flags.
    for kind in [
        MediaType::StaticImage,
        MediaType::Dds,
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
        assert!(
            !pin_chrome_strips::the_caption_rides_in_a_popup(true, true, Some(kind)),
            "{kind:?}"
        );
    }
    assert!(!pin_chrome_strips::the_caption_rides_in_a_popup(
        true, true, None
    ));

    // For EngineSvg/EngineFont both flags must be true (non-running page: `pin_overlay_chrome` =
    // `!page_runs`); either false -> false.
    for kind in [MediaType::EngineSvg, MediaType::EngineFont] {
        assert!(pin_chrome_strips::the_caption_rides_in_a_popup(
            true,
            true,
            Some(kind)
        ));
        assert!(!pin_chrome_strips::the_caption_rides_in_a_popup(
            false,
            true,
            Some(kind)
        ));
        assert!(!pin_chrome_strips::the_caption_rides_in_a_popup(
            true,
            false,
            Some(kind)
        ));
    }
}

/// `EngineSvg` chrome mode follows `page_runs`, not the kind: a non-running page (`.svg`, `.ttf` fixture)
/// is overlay (`overlay`/`hides_chrome` true, window box == media box, media band `(0, height)`); a
/// running HTML page (`render_html = true`) is a band kind (`overlay`/`hides_chrome` false, caption band
/// above content, `chrome = PinChrome::always()`); `.ttf` is `EngineFont` in production but shares the
/// `EngineSvg | EngineFont => !page_runs` arm.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pin_overlay_chrome`,
/// `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`.
/// INVARIANT: `stand_pin(Some(..))` + take-up switches chrome mode; chrome is carried only when
/// `overlay` and `hides_chrome` are unchanged.
#[test]
fn a_pinned_page_floats_its_chrome_over_the_picture_unless_the_page_runs() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let was_rendering = crate::CONFIG.lock().ok().map(|config| config.render_html);

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-page-overlay");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let drawing = folder.join("drawing.svg");
    std::fs::write(&drawing, br#"<svg xmlns="http://www.w3.org/2000/svg"/>"#)
        .expect("a written drawing");
    let specimen = folder.join("specimen.ttf");
    std::fs::write(&specimen, b"not really a font").expect("a written specimen");
    let page = folder.join("page.html");
    std::fs::write(&page, b"<!doctype html><title>a page</title>").expect("a written page");

    // Fixture media slot: one `MediaType::EngineSvg` entry for the `.svg`, `.ttf` and `.html` takes.
    let stand_an_engine_page = || {
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            let mut media = create_loading_media(40, 24);
            media.media_type = MediaType::EngineSvg;
            *current = Some(media);
        }
    };
    let content = (100, 80, 500, 320);

    stand_pin(None);
    stand_an_engine_page();
    let svg = take_up_pinned_window(&drawing, content);
    assert!(
        svg.overlay,
        "a page that does not run is a picture under this app's chrome"
    );
    assert!(
        svg.hides_chrome,
        "so its chrome comes and goes with the pointer"
    );
    assert_eq!(svg.content, content, "the media is the box it was given");
    assert_eq!(
        svg.window_box(),
        content,
        "the caption is over the picture rather than above it"
    );
    let (_, height) = svg.window_size();
    assert_eq!(
        pinned_media_band_rows(&svg),
        (0, height),
        "and the page it frames is drawn the whole window down"
    );

    // `.ttf` fixture: same `pin_overlay_chrome` arm (engine kind), `page_runs` false for non-HTML.
    stand_pin(None);
    stand_an_engine_page();
    let font = take_up_pinned_window(&specimen, content);
    assert!(font.overlay && font.hides_chrome, "a specimen is a picture");

    // `render_html = true` + `.html` -> `webview_preview::page_runs` true -> band kind, caption above media.
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.render_html = true;
    }
    stand_pin(None);
    stand_an_engine_page();
    let running = take_up_pinned_window(&page, content);
    assert!(
        !running.overlay,
        "a page that runs holds the band in front of the pin"
    );
    assert!(!running.hides_chrome, "and its band is never asked away");
    assert_eq!(running.content, content, "the page is the box it was given");
    assert_eq!(
        running.window_box(),
        (content.0, content.1 - svg.caption, content.2, content.3),
        "with the caption in a band of its own above it"
    );

    // Chrome mode change resets chrome (`take_up_pinned_window_with_facts`): hides-chrome ->
    // `PinChrome::hidden()`, band kind -> `PinChrome::always()`; same-mode swaps keep the standing
    // chrome (with `until: None`).
    stand_pin(Some(running));
    stand_an_engine_page();
    let back = take_up_pinned_window(&drawing, content);
    assert!(back.overlay && back.hides_chrome, "the drawing again");
    assert!(
        !back.chrome.caption && !back.chrome.bar,
        "and a chrome that is asked for is not one carried over from a band"
    );
    stand_pin(Some(svg));
    stand_an_engine_page();
    let across = take_up_pinned_window(&page, content);
    assert!(!across.overlay && !across.hides_chrome, "the page again");
    assert!(
        across.chrome.caption && across.chrome.bar,
        "and a band is always there, whatever the pin it replaced was hiding"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    if let Some(was_rendering) = was_rendering {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.render_html = was_rendering;
        }
    }
    let _ = std::fs::remove_dir_all(&folder);
}

#[test]
fn a_pins_chrome_is_asked_for_one_strip_at_a_time() {
    let caption = pinned_caption_height(96, None);
    let pin = overlay_pin((100, 100, 500, 400), PinChrome::always());

    // Top band: y in `[window.1 - margin, window.1 + caption + margin]`, `margin = logical_px(dpi, 24)`;
    // x must also be in `[window.0 - margin, window.2 + margin]`.
    assert_eq!(pin_chrome_near(&pin, Some((300, 100))), (true, false));
    assert_eq!(pin_chrome_near(&pin, Some((300, 90))), (true, false));
    assert_eq!(
        pin_chrome_near(&pin, Some((300, 100 + caption))),
        (true, false)
    );
    assert_eq!(
        pin_chrome_near(&pin, Some((300, 100 + caption + 24))),
        (true, false)
    );
    assert_eq!(
        pin_chrome_near(&pin, Some((300, 100 + caption + 25))),
        (false, false)
    );

    // Middle of the window; x = window.2 + 25 is past `margin` (24 at 96 dpi);
    // `None` cursor -> `(false, false)`.
    assert_eq!(pin_chrome_near(&pin, Some((300, 300))), (false, false));
    assert_eq!(pin_chrome_near(&pin, Some((500 + 25, 100))), (false, false));
    assert_eq!(pin_chrome_near(&pin, None), (false, false));

    // `transport_bar = true`: bottom band y in `[window.3 - transport - margin, window.3 + margin]`;
    // the two bands answer independently as `(near_caption, near_bar)`.
    let mut playing = pin;
    playing.transport_bar = true;
    assert_eq!(
        pin_chrome_near(&playing, Some((300, 400 - 12))),
        (false, true)
    );
    assert_eq!(
        pin_chrome_near(&playing, Some((300, 400 + 24))),
        (false, true)
    );
    assert_eq!(
        pin_chrome_near(&playing, Some((300, 400 - 30 - 25))),
        (false, false)
    );
    assert_eq!(pin_chrome_near(&playing, Some((300, 300))), (false, false));
    assert_eq!(pin_chrome_near(&playing, Some((300, 100))), (true, false));
}

/// `pointer_is_near_the_pin_box`: fixed 48 px margin (`POINTER_NEAR_PIN_PIXELS`, not DPI-scaled); top band
/// y in `[w.1 - 48, w.1 + 96]`, bottom band y in `[w.3 - 96, w.3 + 48]`, x in `[w.0 - 48, w.2 + 48]`;
/// window middle is false.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pointer_is_near_the_pin_box`.
#[test]
fn the_pointer_is_near_a_pin_only_at_the_ends_its_chrome_stands_at() {
    let window = (100, 100, 500, 400);
    assert!(pointer_is_near_the_pin_box(window, (300, 100)));
    assert!(pointer_is_near_the_pin_box(
        window,
        (300, 100 - POINTER_NEAR_PIN_PIXELS)
    ));
    assert!(pointer_is_near_the_pin_box(
        window,
        (300, 400 + POINTER_NEAR_PIN_PIXELS)
    ));
    assert!(pointer_is_near_the_pin_box(
        window,
        (100 - POINTER_NEAR_PIN_PIXELS, 100)
    ));
    assert!(
        !pointer_is_near_the_pin_box(window, (300, 250)),
        "the middle of the picture asks the pin for nothing"
    );
    assert!(!pointer_is_near_the_pin_box(
        window,
        (300, 100 - POINTER_NEAR_PIN_PIXELS - 1)
    ));
    assert!(!pointer_is_near_the_pin_box(
        window,
        (500 + POINTER_NEAR_PIN_PIXELS + 1, 100)
    ));
}

/// `a_pin_asks_the_pointer` is false for an overlay pin at rest (chrome hidden, no hover/tooltip/panel/menu/
/// drag), so the pinned loop may sleep (`the_pin_asks_the_pointer`); each state toggled below flips it true
/// and keeps the short cadence.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::a_pin_asks_the_pointer`.
#[test]
fn an_idle_pin_asks_the_pointer_for_nothing() {
    let mut pin = overlay_pin((100, 100, 500, 400), PinChrome::hidden());
    assert!(
        !a_pin_asks_the_pointer(&pin),
        "a pin with nothing asked of it asks the pointer for nothing"
    );

    pin.chrome.caption = true;
    assert!(
        a_pin_asks_the_pointer(&pin),
        "a strip a hand asked for is a strip the loop has to notice leaving"
    );
    pin.chrome.caption = false;

    pin.hovered = Some(pin_chrome::CaptionButton::Close);
    assert!(a_pin_asks_the_pointer(&pin), "a button under the pointer");
    pin.hovered = None;

    pin.tooltip.button = Some(pin_chrome::CaptionButton::Close);
    assert!(a_pin_asks_the_pointer(&pin), "a name being waited for");
    pin.tooltip.button = None;
    pin.tooltip.shown = Some(pin_chrome::CaptionButton::Close);
    assert!(a_pin_asks_the_pointer(&pin), "a name on the screen");
    pin.tooltip.shown = None;

    pin.volume.open = true;
    assert!(a_pin_asks_the_pointer(&pin), "an open volume panel");
    pin.volume.open = false;

    pin.fps.open = true;
    assert!(a_pin_asks_the_pointer(&pin), "an open pace panel");
    pin.fps.open = false;

    pin.menu.open = true;
    assert!(a_pin_asks_the_pointer(&pin), "an open menu");
    pin.menu.open = false;

    pin.dragging = Some(PinDrag {
        from: (300, 200),
        window: (100, 100, 500, 400),
        action: PinDragAction::Move,
        delivered: true,
        carried: (300, 200),
    });
    assert!(a_pin_asks_the_pointer(&pin), "a drag under the hand");
    pin.dragging = None;

    assert!(
        !a_pin_asks_the_pointer(&pin),
        "and once the hand is gone it asks the pointer for nothing again"
    );
}

#[test]
fn a_pins_chrome_is_shown_and_hidden_by_where_the_pointer_is() {
    let _room = the_room_to_itself();
    let now = Instant::now();
    let content = (100, 100, 500, 400);
    let far = Some((-1000, -1000));
    let near = Some((300, 100 + pinned_caption_height(96, None) / 2));

    // `PinChrome::on_arrival(now)` (test-only) shows both strips until `now + PIN_CHROME_ARRIVAL_SECONDS`
    // (1.5 s) regardless of pointer; 1400 ms is inside the window -> unchanged -> no repaint owed.
    let mut pin = overlay_pin(content, PinChrome::on_arrival(now));
    pin.transport_bar = true;
    assert!(pin.chrome.caption && pin.chrome.bar);
    assert!(!refresh_pin_chrome(
        &mut pin,
        now + Duration::from_millis(1400),
        far
    ));
    assert!(pin.chrome.caption && pin.chrome.bar);

    // At 1500 ms the arrival window expires (`until = None`): strips drop to `(false, false)` in one tick (no
    // fade); `refresh_pin_chrome` returns true because the strip state changed.
    let leaving = now + Duration::from_millis(1500);
    assert!(refresh_pin_chrome(&mut pin, leaving, far));
    assert!(!pin.chrome.caption && !pin.chrome.bar);

    // Same state again (`far`): no change -> returns false.
    assert!(!refresh_pin_chrome(
        &mut pin,
        leaving + Duration::from_secs(1),
        far
    ));
    assert!(!pin.chrome.caption && !pin.chrome.bar);

    // Pointer at the caption band (top) returns `(true, false)`; pointer at the transport bar (bottom)
    // returns `(false, true)`: each strip is asked for by its own band only.
    assert!(refresh_pin_chrome(
        &mut pin,
        leaving + Duration::from_secs(2),
        near
    ));
    assert!(pin.chrome.caption && !pin.chrome.bar);

    let at_the_bar = Some((300, 400 - 12));
    assert!(refresh_pin_chrome(
        &mut pin,
        leaving + Duration::from_secs(3),
        at_the_bar
    ));
    assert!(!pin.chrome.caption && pin.chrome.bar);

    // Same pointer twice is not a change (`false`); a strip leaving IS a change (`true`, hide repaint).
    assert!(!refresh_pin_chrome(
        &mut pin,
        leaving + Duration::from_secs(4),
        at_the_bar
    ));
    assert!(refresh_pin_chrome(
        &mut pin,
        leaving + Duration::from_secs(5),
        far
    ));
    assert!(!pin.chrome.caption && !pin.chrome.bar);

    // `refresh_pin_chrome` reads only `chrome.until`, the pointer (`pin_chrome_near`) and occlusion;
    // `pressed`/`dragging` are ignored, so a press/drag with the pointer far leaves strips hidden -> false.
    let mut pressed = overlay_pin(content, PinChrome::always());
    pressed.chrome = PinChrome {
        caption: false,
        bar: false,
        until: None,
    };
    pressed.pressed = Some(pin_chrome::CaptionButton::Minimize);
    pressed.dragging = Some(PinDrag {
        from: (0, 0),
        window: content,
        action: PinDragAction::Move,
        delivered: true,
        carried: (i32::MIN, i32::MIN),
    });
    assert!(!refresh_pin_chrome(&mut pressed, now, far));
    assert!(!pressed.chrome.caption && !pressed.chrome.bar);

    // `hides_chrome == false` (band kinds: None/Audio/Text/Archive/Peazip/full Pdf/running engine page):
    // the strip block in `refresh_pin_chrome` is skipped, so `PinChrome::always()` stays caption && bar
    // and the call returns false.
    let mut text = overlay_pin(content, PinChrome::always());
    text.overlay = false;
    text.hides_chrome = false;
    assert!(!refresh_pin_chrome(&mut text, now, far));
    assert!(text.chrome.caption && text.chrome.bar);
}

/// `PinTooltip::text_for` names the two hand-off buttons: `OpenWith` -> `Open With {default_app}` (the Shell
/// default program, one fact the icon cannot convey), `OpenWithList` -> `Open With...`. `Previous`/`Next`/
/// `Minimize`/`Maximize`/`Close` -> `None`.
/// `refresh_with_text`: a name appears only after `PIN_TOOLTIP_DELAY` (500 ms) of rest; moving to another
/// button clears `shown` at once and restarts its wait from that tick.
/// XREF: `src/ui/preview_window/pin_model.rs::PinTooltip::text_for`.
#[test]
fn the_two_hand_off_buttons_name_themselves_once_the_pointer_settles() {
    let now = Instant::now();
    let content = (100, 100, 500, 400);

    let mut pin = overlay_pin(content, PinChrome::always());
    pin.tooltip = PinTooltip {
        default_app: "Adobe Photoshop".to_string(),
        ..Default::default()
    };

    // `OpenWith` + non-empty `default_app` -> "Open With Adobe Photoshop" (`pin.caption.open_with`).
    assert_eq!(
        pin.tooltip
            .text_for(pin_chrome::CaptionButton::OpenWith)
            .as_deref(),
        Some("Open With Adobe Photoshop")
    );
    // `OpenWithList` -> "Open With..." (`pin.caption.open_with_list`), independent of `default_app`.
    assert_eq!(
        pin.tooltip
            .text_for(pin_chrome::CaptionButton::OpenWithList)
            .as_deref(),
        Some("Open With...")
    );
    // `Close` / `Next`: `text_for` -> `None` (self-explanatory glyphs carry no tooltip).
    assert_eq!(pin.tooltip.text_for(pin_chrome::CaptionButton::Close), None);
    assert_eq!(pin.tooltip.text_for(pin_chrome::CaptionButton::Next), None);

    // Arrival stamps `since = now`; before `PIN_TOOLTIP_DELAY` (500 ms) `shown` stays None and `refresh`
    // returns false (no repaint owed).
    pin.hovered = Some(pin_chrome::CaptionButton::OpenWith);
    assert!(!pin.tooltip.refresh(pin.hovered, now));
    assert!(!pin
        .tooltip
        .refresh(pin.hovered, now + PIN_TOOLTIP_DELAY / 2));
    assert_eq!(pin.tooltip.shown, None);

    // At exactly `PIN_TOOLTIP_DELAY`: `shown` becomes `Some(OpenWith)` and `refresh` returns true once.
    let said = now + PIN_TOOLTIP_DELAY;
    assert!(pin.tooltip.refresh(pin.hovered, said));
    assert_eq!(pin.tooltip.shown, Some(pin_chrome::CaptionButton::OpenWith));
    assert!(!pin
        .tooltip
        .refresh(pin.hovered, said + Duration::from_secs(1)));

    // Target change -> `shown` None (returns true) and `since` restarts now; another button waits a full
    // `PIN_TOOLTIP_DELAY` from its own arrival tick.
    pin.hovered = Some(pin_chrome::CaptionButton::OpenWithList);
    assert!(pin
        .tooltip
        .refresh(pin.hovered, said + Duration::from_secs(1)));
    assert_eq!(pin.tooltip.shown, None);
    assert!(!pin
        .tooltip
        .refresh(pin.hovered, said + Duration::from_millis(1)));
    assert!(pin.tooltip.refresh(
        pin.hovered,
        said + Duration::from_secs(1) + PIN_TOOLTIP_DELAY
    ));
    assert_eq!(
        pin.tooltip.shown,
        Some(pin_chrome::CaptionButton::OpenWithList)
    );

    // Target None (pointer left the caption): `shown` clears (returns true), then stays None.
    assert!(pin.tooltip.refresh(None, said + Duration::from_secs(3)));
    assert_eq!(pin.tooltip.shown, None);

    // Empty `default_app` (no association): `OpenWith` -> None; `OpenWithList` still says "Open With...".
    let unnamed = PinTooltip::default();
    assert_eq!(unnamed.text_for(pin_chrome::CaptionButton::OpenWith), None);
    assert_eq!(
        unnamed
            .text_for(pin_chrome::CaptionButton::OpenWithList)
            .as_deref(),
        Some("Open With..."),
        "the list is there whatever the machine has filed the format under"
    );
}

/// `PinTooltip::text_for(CaptionButton::FullMode)` names the mode a press switches to: `tray.preview_mode`
/// ("Preview Mode") while `the_pinned_document_is_full()`, else `tray.pdf_full_mode` ("Full Mode"); same
/// keys as `src/ui/preview_window/pin_bubble.rs::bubble_menu_row_label`.
#[test]
fn the_full_mode_caption_button_names_the_mode_a_press_switches_to() {
    let _room = the_room_to_itself();
    let was = the_pinned_document_is_full();
    let tooltip = PinTooltip::default();

    set_the_pins_document_full(true);
    assert_eq!(
        tooltip
            .text_for(pin_chrome::CaptionButton::FullMode)
            .as_deref(),
        Some("Preview Mode"),
        "a pin held in Full Mode says what a press will change it to"
    );
    set_the_pins_document_full(false);
    assert_eq!(
        tooltip
            .text_for(pin_chrome::CaptionButton::FullMode)
            .as_deref(),
        Some("Full Mode"),
        "and a pin standing as the single page says Full Mode"
    );
    set_the_pins_document_full(was);
}

/// Tooltip naming through `refresh_pin_chrome` works for both caption placements (`overlay` true/false):
/// pointer in the caption band + `pin.hovered = Some(button)` shows the name after `PIN_TOOLTIP_DELAY` and
/// keeps no repaint owed while unchanged.
/// GOTCHA: fixture sets only `pin.overlay` (`hides_chrome` stays true from `overlay_pin`); only
/// `pinned_caption_height(dpi, None)` and `window_box()` differ between the two cases.
#[test]
fn a_caption_says_its_name_whatever_kind_of_pin_it_is_on() {
    let _room = the_room_to_itself();
    let now = Instant::now();
    let content = (100, 100, 500, 400);

    for (name, overlay) in [("a picture", true), ("a page of text", false)] {
        let mut pin = overlay_pin(content, PinChrome::always());
        pin.overlay = overlay;
        pin.hovered = Some(pin_chrome::CaptionButton::OpenWithList);

        // Caption band placement differs: overlay -> window == media box (over first media rows);
        // band kind -> `window_box()` starts `caption` above content (`PinnedPreview::window_box`).
        let window = pin.window_box();
        let on_the_caption = Some((
            window.0 + 300,
            window.1 + pinned_caption_height(pin.dpi, None) / 2,
        ));

        // First tick returns true for the chrome settle (bar true -> false, `transport_bar` false) and stamps
        // `tooltip.button`'s `since = now`; `shown` is still None (arriving is not saying).
        let _ = refresh_pin_chrome(&mut pin, now, on_the_caption);
        assert_eq!(pin.tooltip.shown, None, "{name}: arriving is not saying");

        // At `now + PIN_TOOLTIP_DELAY`: `shown = Some(OpenWithList)` in both cases; returns true.
        let said_at = now + PIN_TOOLTIP_DELAY;
        assert!(
            refresh_pin_chrome(&mut pin, said_at, on_the_caption),
            "{name}: a name is a repaint the window owes"
        );
        assert_eq!(
            pin.tooltip.shown,
            Some(pin_chrome::CaptionButton::OpenWithList),
            "{name}: the button under the pointer names itself"
        );

        // Same pointer and state on the next tick: `refresh_with_text` returns false (unchanged).
        assert!(!refresh_pin_chrome(
            &mut pin,
            said_at + Duration::from_secs(1),
            on_the_caption
        ));
    }
}

/// `PinTooltip::refresh_with_text`: written-line targets (`CaptionTextPart::Detail` / `Filename`) use the
/// same `PIN_TOOLTIP_DELAY` (500 ms) as button names; one tooltip slot only (`text` wins over `button`),
/// and a target change clears the shown tooltip immediately then waits from scratch.
#[test]
fn a_caption_text_tooltip_waits_a_moment_and_hands_over() {
    let now = Instant::now();
    let mut tooltip = PinTooltip::default();
    let detail = pin_chrome::CaptionTextPart::Detail;
    let filename = pin_chrome::CaptionTextPart::Filename;

    // Target `Detail` arrives: `text_shown` stays None until `PIN_TOOLTIP_DELAY`; refresh false.
    assert!(!tooltip.refresh_with_text(None, Some(detail), now));
    assert!(!tooltip.refresh_with_text(None, Some(detail), now + PIN_TOOLTIP_DELAY / 2));
    assert_eq!(tooltip.text_shown, None);

    let said = now + PIN_TOOLTIP_DELAY;
    assert!(tooltip.refresh_with_text(None, Some(detail), said));
    assert_eq!(tooltip.text_shown, Some(detail));
    assert!(!tooltip.refresh_with_text(None, Some(detail), said + Duration::from_secs(1)));

    // Target change to `Filename`: old `text_shown` clears at once (true); new wait starts at this tick.
    assert!(tooltip.refresh_with_text(None, Some(filename), said + Duration::from_secs(1)));
    assert_eq!(tooltip.text_shown, None);
    assert!(!tooltip.refresh_with_text(
        None,
        Some(filename),
        said + Duration::from_secs(1) + Duration::from_millis(1)
    ));
    assert!(tooltip.refresh_with_text(
        None,
        Some(filename),
        said + Duration::from_secs(1) + PIN_TOOLTIP_DELAY
    ));
    assert_eq!(tooltip.text_shown, Some(filename));

    // Button target wins the one slot: text clears; after `PIN_TOOLTIP_DELAY` `shown` = button; target None
    // clears both `shown` and `text_shown`.
    let button = pin_chrome::CaptionButton::OpenWithList;
    assert!(tooltip.refresh_with_text(Some(button), None, said + Duration::from_secs(2)));
    assert_eq!(tooltip.text_shown, None);
    assert!(tooltip.refresh_with_text(
        Some(button),
        None,
        said + Duration::from_secs(2) + PIN_TOOLTIP_DELAY
    ));
    assert_eq!(tooltip.shown, Some(button));
    assert!(tooltip.refresh(None, said + Duration::from_secs(4)));
    assert_eq!(tooltip.shown, None);
    assert_eq!(tooltip.text_shown, None);
}

/// Centre of a sound card window button (`AlwaysOnTop`, `Detach`, `Minimize`, `Close`) in window coords,
/// from `audio_preview::control_box` (hit box: top 0 .. `window_button_reach`), not a copied layout.
/// UNIT: window/card px (a sound card has no caption/transport, `pinned_media_band_rows().0 == 0`).
fn a_sound_window_button_point(pin: &PinnedPreview, control: CardControl) -> (i32, i32) {
    let (width, _) = pin.window_size();
    let box_ = audio_preview::control_box(
        control,
        width as u32,
        pin.dpi,
        current_audio_options(),
        true,
    )
    .expect("a box on a card that carries its controls");

    ((box_.left + box_.right) / 2, (box_.top + box_.bottom) / 2)
}

/// Window-button hit boxes (`audio_preview::control_box` hit variant): answered from `y = 0` (window top edge)
/// through `box_.bottom - 1` (`window_button_reach` = drawn bottom + cushion), not at `box_.bottom` itself
/// (half-open); checked for `AlwaysOnTop`, `Minimize`, `Close`.
#[test]
fn a_sounds_window_buttons_are_answered_over_the_margin_they_stand_in() {
    let _room = the_room_to_itself();

    let mut pin = sound_pin();
    pin.audio_window_buttons = true;
    let (width, _) = pin.window_size();

    for control in [
        CardControl::AlwaysOnTop,
        CardControl::Minimize,
        CardControl::Close,
    ] {
        let box_ = audio_preview::control_box(
            control,
            width as u32,
            pin.dpi,
            current_audio_options(),
            true,
        )
        .expect("a box on a card that carries its controls");
        let middle = (box_.left + box_.right) / 2;

        // Button middle and window's own top row (y = 0): hit box starts at window top (`window_button_boxes`).
        assert_eq!(
            pin_audio_control_at(&pin, middle, (box_.top + box_.bottom) / 2),
            Some(control),
            "the middle of {control:?}'s box is {control:?}"
        );
        assert_eq!(
            pin_audio_control_at(&pin, middle, 0),
            Some(control),
            "and so is the window's own top row, where the cushion reaches"
        );

        // Cushion is inside the hit box: `box_.bottom - 1` answers, `box_.bottom` is card margin -> None.
        assert_eq!(
            pin_audio_control_at(&pin, middle, box_.bottom - 1),
            Some(control),
            "the cushion's last row is still {control:?}"
        );
        assert_eq!(
            pin_audio_control_at(&pin, middle, box_.bottom),
            None,
            "while a row below it is the card's own margin"
        );
    }
}

/// Test probe: `pin.audio_pressed` (card control a press armed), `None` when no pin is up.
fn the_pressed_control() -> Option<CardControl> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.audio_pressed))
}

/// Press on a sound card's `Minimize`/`Close` arms `pin.audio_pressed` (no command, `dragging` stays None);
/// held release on the same box clears the arm and queues `PinCommand::Minimize`/`Close`.
/// `Minimize` -> `collapse_pin()` (bubble or taskbar per `pin_minimize_to`); `Close` -> `Reason::Closed`
/// (`src/ui/preview_window/pin_geometry.rs::pin_command_request`).
#[test]
fn a_sounds_window_buttons_ask_the_pin_for_its_two_ways_out() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    for (control, command) in [
        (CardControl::Minimize, PinCommand::Minimize),
        (CardControl::Close, PinCommand::Close),
    ] {
        // Fixture sets `audio_window_buttons = true` (hover state near the buttons); GOTCHA:
        // `pin_audio_control_at` -> `audio_preview::control_at` answers window buttons even when false —
        // the flag gates paint and hover, not hit-testing.
        let mut shown = sound_pin();
        shown.audio_window_buttons = true;
        stand_pin(Some(shown));
        take_pin_commands();

        let (x, y) = a_sound_window_button_point(&sound_pin(), control);
        assert!(
            unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on {control:?} is the card's to act on"
        );
        assert_eq!(
            the_pressed_control(),
            Some(control),
            "so the press armed it"
        );
        assert!(
            take_pin_commands().is_empty(),
            "and a press alone asks for nothing — the command is the release's to ask for"
        );
        assert!(
            pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| pin.dragging.is_none()))
                .unwrap_or(false),
            "and a press on a button is not a hand carrying the window"
        );

        let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
        assert!(
            unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
            "and the pointer is still on it, so the release is the card's own to answer"
        );
        assert_eq!(
            take_pin_commands(),
            vec![command],
            "which asks for the command the button exists to ask for"
        );
        assert_eq!(the_pressed_control(), None, "and the button is let go of");
    }

    stand_pin(previous_pin);
}

#[test]
fn a_sounds_always_on_top_button_toggles_pin_always_on_top() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let mut shown = sound_pin();
    shown.audio_window_buttons = true;
    stand_pin(Some(shown));

    let (x, y) = a_sound_window_button_point(&sound_pin(), CardControl::AlwaysOnTop);
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on AlwaysOnTop is the card's to act on"
    );
    assert_eq!(
        the_pressed_control(),
        Some(CardControl::AlwaysOnTop),
        "so the press armed it"
    );

    let before = pin_always_on_top();
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "the release triggers AlwaysOnTop toggle"
    );
    // Release only queues `TrayMessage::TogglePinAlwaysOnTop`; the tray side owns the setting write
    // (`src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked` ->
    // `src/shell/tray/commands/toggles.rs::toggle_pin_always_on_top`).
    crate::shell::explorer_hook::answer_what_the_preview_side_asked();
    assert_eq!(
        pin_always_on_top(),
        !before,
        "AlwaysOnTop state was toggled"
    );
    assert_eq!(the_pressed_control(), None, "and the button is let go of");

    // Press/release again + answer restores the original `pin_always_on_top()` (`before`).
    assert!(unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) });
    assert!(unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) });
    crate::shell::explorer_hook::answer_what_the_preview_side_asked();
    assert_eq!(pin_always_on_top(), before, "restored to original state");

    stand_pin(previous_pin);
}

/// Test guard for `config.pin_always_on_top` and `config.pin_always_on_top_affect_detached_window`
/// (tray row Shared Across Windows); restores both on drop.
struct PinAlwaysOnTopSettings {
    always_on_top: bool,
    affect_detached_window: bool,
}

impl PinAlwaysOnTopSettings {
    fn stood_at(always_on_top: bool, affect_detached_window: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = Self {
            always_on_top: config.pin_always_on_top,
            affect_detached_window: config.pin_always_on_top_affect_detached_window,
        };
        config.pin_always_on_top = always_on_top;
        config.pin_always_on_top_affect_detached_window = affect_detached_window;
        was
    }
}

impl Drop for PinAlwaysOnTopSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.pin_always_on_top = self.always_on_top;
            config.pin_always_on_top_affect_detached_window = self.affect_detached_window;
        }
    }
}

/// Test guard marking this process a detached window (`app::detach::this_window_is_its_own`) plus
/// `remember_the_detached_windows_always_on_top(always_on_top)`; `Drop` calls `forget_this_window_is_its_own`
/// (clears detached flag, remembered always-on-top and both volume latches).
struct DetachedWindowForTheTest;

impl DetachedWindowForTheTest {
    fn detached_with(always_on_top: bool) -> Self {
        crate::app::detach::this_window_is_its_own();
        crate::app::detach::remember_the_detached_windows_always_on_top(always_on_top);
        Self
    }
}

impl Drop for DetachedWindowForTheTest {
    fn drop(&mut self) {
        crate::app::detach::forget_this_window_is_its_own();
    }
}

/// Detached sound card `AlwaysOnTop` button: with `pin_always_on_top_affect_detached_window` off it flips the
/// window's own remembered answer (`detached_always_on_top()`), sends `PreviewMessage::PinChanged` via
/// `refresh_pin` — no `ConfigChanged`, no tray toggle; global `pin_always_on_top` and config stay put.
/// With the row on it queues `TrayMessage::TogglePinAlwaysOnTop`; the tray flips the global setting and the
/// detached window follows it (`pin_always_on_top_for`).
#[test]
fn a_detached_sounds_always_on_top_button_moves_only_its_own_answer_unless_affect_detached_window_is_on(
) {
    let _room = the_room_to_itself();
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    // Drain any `pin_playlist.pressed` left by an earlier test: `pinned_release` asks the band first
    // (`pin_playlist::release`), so a stale press would swallow this release.
    let _ = unsafe { pin_playlist::release(HWND(0x1000 as *mut _)) };
    let previous_pin = take_pin_for_a_test();
    let _settings = PinAlwaysOnTopSettings::stood_at(true, false);

    let mut shown = sound_pin();
    shown.audio_window_buttons = true;
    stand_pin(Some(shown));

    let (x, y) = a_sound_window_button_point(&sound_pin(), CardControl::AlwaysOnTop);
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));

    // Shared Across Windows off, detached: only this window's remembered answer moves.
    {
        let _detached = DetachedWindowForTheTest::detached_with(true);
        crate::app::seam::take_tray_messages();
        let (sender, asked) = channel();
        let previous_sender = PREVIEW_SENDER
            .lock()
            .ok()
            .and_then(|mut held| held.replace(sender));
        assert!(
            unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on AlwaysOnTop is the card's to act on"
        );
        assert!(unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) });
        if let Ok(mut held) = PREVIEW_SENDER.lock() {
            *held = previous_sender;
        }
        let asked: Vec<PreviewMessage> = asked.try_iter().collect();
        assert!(
            asked
                .iter()
                .any(|message| matches!(message, PreviewMessage::PinChanged)),
            "the detached window asks its own loop to repaint"
        );
        assert!(
            asked
                .iter()
                .all(|message| !matches!(message, PreviewMessage::ConfigChanged)),
            "and publishes no configuration change"
        );
        assert_eq!(
            crate::app::detach::detached_always_on_top(),
            Some(false),
            "the window's own answer flipped"
        );
        assert!(!pin_always_on_top(), "the detached window answers off now");
        assert!(
            crate::config::snapshot().pin_always_on_top,
            "the global setting is untouched"
        );
        assert!(
            !crate::app::seam::take_tray_messages()
                .iter()
                .any(|message| matches!(
                    message,
                    crate::app::seam::TrayMessage::TogglePinAlwaysOnTop
                )),
            "no toggle was sent to the tray"
        );
        assert_eq!(the_pressed_control(), None, "and the button is let go of");
    }

    // Shared Across Windows on, detached: button -> tray toggle -> global setting flips; window follows.
    {
        let _detached = DetachedWindowForTheTest::detached_with(true);
        {
            let mut config = crate::CONFIG.lock().expect("the configuration");
            config.pin_always_on_top = true;
            config.pin_always_on_top_affect_detached_window = true;
        }
        crate::app::seam::take_tray_messages();
        assert!(unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) });
        assert!(unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) });
        let told = crate::app::seam::take_tray_messages();
        assert!(
            told.iter().any(|message| matches!(
                message,
                crate::app::seam::TrayMessage::TogglePinAlwaysOnTop
            )),
            "with Shared Across Windows on the button asks the tray to flip the setting"
        );
        crate::shell::tray::toggle_pin_always_on_top();
        assert!(
            !crate::config::snapshot().pin_always_on_top,
            "the global setting moved"
        );
        assert!(
            !pin_always_on_top(),
            "and the detached window follows the new global answer"
        );
        assert_eq!(the_pressed_control(), None, "and the button is let go of");
    }

    stand_pin(previous_pin);
}

/// Move road (`pinned_mouse_move`): `refresh_pin_chrome` -> `pin_audio_hover_refresh` (screen point from the
/// `window_box()` origin) and the inline audio hover arm both apply the two-axis test: x in
/// `window_button_span` AND y in `window_button_band`; leaving either axis hides the buttons. A change sets
/// `pin.audio_window_buttons` and `AUDIO_CARD_DIRTY` (card repaint owed).
#[test]
fn a_hand_near_the_top_border_brings_a_sounds_window_buttons_up() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();

    stand_pin(Some(sound_pin()));
    let pin = sound_pin();
    let band = audio_preview::window_button_band(96, current_audio_options());
    let (x, on_a_button) = a_sound_window_button_point(&pin, CardControl::AlwaysOnTop);

    // In the band (y = 1) but at card x = 1 (outside `window_button_span` left margin): no button near -> false.
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), 1, 1) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(false),
        "a hand in the top band at the card's left is a hand near no button"
    );
    assert!(
        !AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and asks the card for nothing"
    );

    // On the AlwaysOnTop hit box (both axes): buttons up, `AUDIO_CARD_DIRTY` set.
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, on_a_button) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(true),
        "a hand on a window button's own box is a hand asking for the four window buttons"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the buttons coming up is a change of the card, which is what shows them"
    );

    // y == window_button_band (half-open band): buttons off, card repaint owed.
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, band) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(false),
        "a hand below the band is a hand asking for the corner back"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and their going away is a change of the card as well"
    );

    stand_pin(previous_pin);
}

/// Tick road (`pin_audio_hover_refresh(pin, Some(screen_cursor))`): window-local `(x, y)` from
/// `window_box()` origin; same two-axis test (`pin_audio_window_buttons_at`) and same `AUDIO_CARD_DIRTY` on
/// change. Cursor off the window or answer unchanged -> false, not dirty.
#[test]
fn the_tick_asks_for_the_window_buttons_where_a_hand_is_near_the_top_border() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();

    let pin = sound_pin();
    let window = pin.window_box();
    let band = audio_preview::window_button_band(96, current_audio_options());
    let (x, y) = a_sound_window_button_point(&pin, CardControl::AlwaysOnTop);
    let on_a_button = (window.0 + x, window.1 + y);
    stand_pin(Some(pin));

    // Top band at window left margin (x = 10, outside span): false, unchanged, not dirty.
    let in_the_band = (window.0 + 10, window.1 + 1);
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some(in_the_band)))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(false),
        "a screen cursor in the top band at the card's left is near no button"
    );
    assert_eq!(changed, Some(false), "and nothing is asked of the card");

    // Screen cursor on AlwaysOnTop hit box: `audio_window_buttons = true`, changed, dirty.
    AUDIO_CARD_DIRTY.store(false, Ordering::Release);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some(on_a_button)))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(true),
        "a screen cursor on a window button is a hand near the buttons"
    );
    assert_eq!(
        changed,
        Some(true),
        "and the tick owes the card a repaint, which is what shows them"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the card is asked for by name"
    );

    // Same cursor again: `changed == false`, `AUDIO_CARD_DIRTY` stays false.
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some(on_a_button)))
    });
    assert_eq!(
        changed,
        Some(false),
        "the same answer twice is not a change"
    );
    assert!(
        !AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and nothing is asked of the card"
    );

    // y == window_button_band (half-open band): buttons off, changed, dirty.
    let below_the_band = (window.0 + x, window.1 + band);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some(below_the_band)))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.audio_window_buttons)),
        Some(false),
        "a screen cursor below the band is a hand asking for the corner back"
    );
    assert_eq!(
        changed,
        Some(true),
        "and the tick owes the card a repaint again"
    );
    assert!(
        AUDIO_CARD_DIRTY.swap(false, Ordering::AcqRel),
        "and the card is asked for by name"
    );

    // x < window.0 (off the window): already hidden -> no change, not dirty.
    let off_the_window = (window.0 - 10, window.1 + 1);
    let changed = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(pin_audio_hover_refresh(pin, Some(off_the_window)))
    });
    assert_eq!(changed, Some(false), "a hand off the window is nothing new");

    stand_pin(previous_pin);
}

/// `pin_audio_window_buttons_at` both axes at 96 and 192 dpi: `y < window_button_band` (hit-box height =
/// `window_button_reach`) AND `left <= x < right` from `window_button_span` (`always_on_top.drawn.left -
/// margin`, `close.drawn.right + margin`, `margin = 16` logical px).
/// Edge pixels: `left`, `right - 1` true; `left - 1`, `right` false; x = 1 false; `y == band` false.
#[test]
fn a_sounds_window_buttons_are_asked_for_on_both_axes() {
    // `pinned_audio_options(&pin)` falls back to config `audio_scale` (sound_pin stores none); both the
    // test's span and `pin_audio_window_buttons_at` re-read it, so `_room` keeps another test from changing
    // the config scale between the two reads.
    let _room = the_room_to_itself();
    for dpi in [96u32, 192] {
        let mut pin = sound_pin();
        pin.dpi = dpi;

        let width = (pin.content.2 - pin.content.0).max(1);
        let options = pinned_audio_options(&pin);
        let band = audio_preview::window_button_band(dpi, options);
        let (left, right) = audio_preview::window_button_span(dpi, options, width);
        let button =
            audio_preview::control_box(CardControl::AlwaysOnTop, width as u32, dpi, options, true)
                .expect("a box on a card that carries its controls");
        let x = (button.left + button.right) / 2;
        let y = (button.top + button.bottom) / 2;

        assert!(
            !pin_audio_window_buttons_at(&pin, 1, 1),
            "at {dpi} dpi: the card's top-left is in the band and across the card from the buttons"
        );
        assert!(
            pin_audio_window_buttons_at(&pin, x, y),
            "at {dpi} dpi: the always-on-top button's own box is near the buttons"
        );
        assert!(
            pin_audio_window_buttons_at(&pin, left, 1),
            "at {dpi} dpi: the margin's own edge is still near them"
        );
        assert!(
            !pin_audio_window_buttons_at(&pin, left - 1, 1),
            "at {dpi} dpi: a pixel past the margin is past the buttons"
        );
        assert!(
            pin_audio_window_buttons_at(&pin, right - 1, 1),
            "at {dpi} dpi: the other margin's own edge is still near them"
        );
        assert!(
            !pin_audio_window_buttons_at(&pin, right, 1),
            "at {dpi} dpi: and a pixel past it is past the buttons"
        );
        assert!(
            !pin_audio_window_buttons_at(&pin, x, band),
            "at {dpi} dpi: a hand at the buttons' column but below the band is past them"
        );
    }
}

/// `pinned_audio_control_release`: the release activates only when `pin_audio_control_at` still names the
/// pressed control under the pointer; it returns true whenever a press was armed, with no `PinCommand`
/// queued and `pin.audio_pressed` cleared.
#[test]
fn a_press_that_slides_off_a_sounds_window_button_asks_for_nothing() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // Fixture sets `audio_window_buttons = true`; GOTCHA: hit-testing does not require it
    // (`audio_preview::control_at` answers window buttons regardless; the flag gates paint/hover).
    let mut shown = sound_pin();
    shown.audio_window_buttons = true;
    stand_pin(Some(shown));
    let (x, y) = a_sound_window_button_point(&sound_pin(), CardControl::Minimize);
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the minimize button is the card's to act on"
    );

    // Pointer off the window entirely (-1000, -1000): `pin_audio_control_at` -> None != pressed.
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), -1000, -1000) };
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), -1000, -1000, &window) },
        "the release is the card's to answer, wherever the pointer came to rest"
    );

    assert_eq!(
        take_pin_command(),
        None,
        "a press that slid off asks for nothing"
    );
    assert_eq!(the_pressed_control(), None, "and no button is left held");

    stand_pin(previous_pin);
}

/// `pinned_minimize_box` anchors the bubble: sound card -> `CardControl::Minimize` hit box from
/// `audio_preview::control_box` (`box_.1 == window.1`, centre in window's right and top halves); other pins
/// -> caption `CaptionButton::Minimize` rect from `pin_chrome::button_boxes` (not the window corner).
#[test]
fn a_sounds_bubble_takes_the_place_of_the_minimize_button() {
    let _room = the_room_to_itself();

    let pin = sound_pin();
    let window = pin.window_box();

    let box_ = pinned_minimize_box(&pin);
    let (width, _) = pin.window_size();
    let button = audio_preview::control_box(
        CardControl::Minimize,
        width as u32,
        pin.dpi,
        current_audio_options(),
        true,
    )
    .expect("a minimize on a card that carries its controls");

    assert_eq!(
        box_,
        (
            window.0 + button.left,
            window.1 + button.top,
            window.0 + button.right,
            window.1 + button.bottom,
        ),
        "the bubble is centred on the minimize's own box"
    );

    // Hit box top is 0 (`window_button_boxes` `hit`), so the anchor starts at `window.1`; its centre lies in
    // the window's right and top halves (the two assertions below; no fixed edge offset).
    assert_eq!(
        box_.1, window.1,
        "the bubble's box begins at the window's own top edge"
    );
    let centre = ((box_.0 + box_.2) / 2, (box_.1 + box_.3) / 2);
    assert!(
        centre.0 > (window.0 + window.2) / 2,
        "and its centre is in the window's right half"
    );
    assert!(centre.1 < (window.1 + window.3) / 2, "and in its top half");

    // Non-audio pin: anchor is the caption's `CaptionButton::Minimize` box from
    // `pin_chrome::button_boxes(width, caption, dpi, framed, full_mode_offered = false)`.
    let picture = overlay_pin((100, 100, 500, 300), PinChrome::always());
    let picture_window = picture.window_box();
    let caption_minimize = pin_chrome::button_boxes(
        picture_window.2 - picture_window.0,
        picture.caption,
        picture.dpi,
        picture.frame != PinFrame::None,
        false,
    )
    .into_iter()
    .find(|button| button.kind == pin_chrome::CaptionButton::Minimize)
    .expect("a caption carries a minimize");
    assert_eq!(
        pinned_minimize_box(&picture),
        (
            picture_window.0 + caption_minimize.rect.left,
            picture_window.1 + caption_minimize.rect.top,
            picture_window.0 + caption_minimize.rect.right,
            picture_window.1 + caption_minimize.rect.bottom,
        ),
        "a picture's bubble is the caption's own minimize, as it has always been"
    );
}

/// Bubble play on a collapsed sound with Preview Settings -> Audio -> Pin Mode -> Pause on Minimize
/// (`pin_pause_audio = true`): `toggle_pinned_by_key` gives back `BubblePause::Player(12.5)` via
/// `put_back_bubble_playback` (starts FFmpeg player at 12.5, clears the park) and sets `bubble_run = true`,
/// so the same tick's `settle_bubble_playback` does not re-park it.
/// A second press is an ordinary hold (ends the player); `restore_pin` clears `collapsed`/`bubble_run` and
/// leaves the hold standing (a pointer-asked hold is not a collapse park).
#[test]
fn a_play_on_a_collapsed_pins_bubble_begins_the_parked_sound_again() {
    let _room = the_room_to_itself();
    let _switches = PausePreviewSettings::stood_at(true, true);

    let path = a_remembered_sound("rust-hover-preview-pin-bubble-play");

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);

    // Card media with no player behind it: the park killed the collapse's FFmpeg player
    // (`bubble_playback_to_park`), so `CURRENT_MEDIA.video_process` is None.
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = load_audio_card(&path, 240, 80, 96);
    }

    let mut pin = sound_pin();
    pin.path = path.clone();
    pin.collapsed = true;
    pin.bubble_pause = Some(BubblePause::Player(12.5));
    stand_pin(Some(pin));

    let mut started = None;
    let mut offset = 0.0;
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);

    assert!(
        started.is_some(),
        "a player of this app's is begun again: a park ended is a park a press gives back"
    );
    assert_eq!(
        offset, 12.5,
        "and it is begun at the second the park wrote down"
    );
    assert!(
        pin_bubble_pause().is_none(),
        "the bubble holds no park for the sound it has just given back"
    );
    let running = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.video_process.is_some()))
        .unwrap_or(false);
    assert!(running, "and it is behind the card");

    // Tick after the press: `settle_bubble_playback` returns early because `pin.bubble_run` is true.
    settle_bubble_playback(&mut started, &mut offset);
    assert!(
        started.is_some(),
        "the switches do not park the sound back over the hand that asked for it"
    );
    assert_eq!(offset, 12.5, "nor take the clock the card is drawn from");
    assert!(
        pin_bubble_pause().is_none(),
        "and the bubble still holds no park"
    );

    // Second press (no park now): `toggle_the_player_on_screen` -> `toggle_pinned_audio` ends the player.
    toggle_pinned_by_key(&mut started, &mut offset, &mut None);
    assert!(
        started.is_none(),
        "a player of this app's is ended by the hold"
    );

    restore_pin(&a_restored_window(), PinRestore::Pressed);
    let collapsed = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.collapsed))
        .expect("a pin is up");
    assert!(!collapsed, "the pin is up again");
    assert!(
        started.is_none(),
        "and the hold is still there: what is not playing is not parked"
    );

    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    let _ =
        std::fs::remove_dir_all(std::env::temp_dir().join("rust-hover-preview-pin-bubble-play"));
}

/// `pin_audio_command_bar_band` at 96 and 192 dpi: band = union of `Seek` bar and `Previous` row boxes
/// +/- `AUDIO_COMMAND_BAR_REVEAL_PIXELS` (16 logical px); test checks the same via `Play` + `Seek` boxes
/// (row buttons share top/bottom). `pin_audio_hover_refresh` gives `audio_hovered = None` on artwork
/// (1, 1) and one row above `top`, `Some(Seek)` on the bar row and `Some(control)` on each of the four
/// window buttons (`pin_audio_control_revealed` is unconditional for those four).
#[test]
fn a_hand_on_the_artwork_does_not_ask_the_cards_command_bar_out() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    for dpi in [96u32, 192] {
        let mut pin = sound_pin();
        pin.dpi = dpi;
        let window = pin.window_box();
        let width = (pin.content.2 - pin.content.0).max(1) as u32;
        let play = audio_preview::control_box(
            CardControl::Play,
            width,
            dpi,
            current_audio_options(),
            true,
        )
        .expect("a button on the card's own row");
        let bar = audio_preview::control_box(
            CardControl::Seek,
            width,
            dpi,
            current_audio_options(),
            true,
        )
        .expect("the card's own bar");
        let (top, bottom) = pin_audio_command_bar_band(&pin).expect("a band over the row's rows");
        let margin = logical_px(dpi, AUDIO_COMMAND_BAR_REVEAL_PIXELS);
        assert_eq!(
            (top, bottom),
            (
                play.top.min(bar.top) - margin,
                bar.bottom.max(play.bottom) + margin
            ),
            "the band is the row widened by the margin at this display's scale"
        );

        stand_pin(Some(pin));

        let hovered_at = |x: i32, y: i32| {
            pin_state().and_then(|mut pinned| {
                let pin = pinned.pin_mut()?;
                let _ = pin_audio_hover_refresh(pin, Some((x, y)));
                Some(pin.audio_hovered)
            })
        };

        // Artwork top-left (1, 1): inside the card, outside every control -> `audio_hovered = None`.
        assert_eq!(
            hovered_at(window.0 + 1, window.1 + 1),
            Some(None),
            "a hand on the artwork asks for nothing at {dpi} dpi"
        );

        // Centre of the Seek bar box: inside `pin_audio_command_bar_band` -> `Some(Seek)`.
        assert_eq!(
            hovered_at(
                window.0 + (bar.left + bar.right) / 2,
                window.1 + (bar.top + bar.bottom) / 2
            ),
            Some(Some(CardControl::Seek)),
            "a hand on the command bar's own row is a hand on its bar at {dpi} dpi"
        );

        // The four window buttons (AlwaysOnTop, Detach, Minimize, Close): `pin_audio_control_revealed`
        // returns true for them with no y-band gate; a pointer on one yields that control.
        for control in [
            CardControl::AlwaysOnTop,
            CardControl::Detach,
            CardControl::Minimize,
            CardControl::Close,
        ] {
            let button =
                audio_preview::control_box(control, width, dpi, current_audio_options(), true)
                    .expect("a window button in the card's own corner");
            assert_eq!(
                hovered_at(
                    window.0 + (button.left + button.right) / 2,
                    window.1 + (button.top + button.bottom) / 2
                ),
                Some(Some(control)),
                "a hand on {control:?}'s own box is a hand on it at {dpi} dpi"
            );
        }

        // y = top - 1 (one row above the band): outside `top..bottom` -> None.
        assert_eq!(
            hovered_at(window.0 + (bar.left + bar.right) / 2, window.1 + top - 1),
            Some(None),
            "a hand past the margin is a hand on the artwork at {dpi} dpi"
        );
    }

    stand_pin(previous_pin);
}

/// Explorer hook path: `publish_pin_button_boxes` publishes `pin_audio_control_rects` (nine card control
/// hit boxes in screen coords; no caption strip since `caption = 0`); `pin_button_covers` is true on the
/// AlwaysOnTop box and false on card artwork, so the hook does not read the press as a listing pick.
/// XREF: `src/ui/preview_window.rs::publish_pin_button_boxes`, `src/app/seam.rs::pin_button_covers`,
/// `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::follow`.
#[test]
fn a_sounds_always_on_top_button_is_the_pins_own_and_not_a_file_under_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let pin = sound_pin();
    let window = pin.window_box();
    let (_, height) = pin.window_size();
    stand_pin(Some(pin));

    let (x, y) = a_sound_window_button_point(&sound_pin(), CardControl::AlwaysOnTop);
    publish_pin_button_boxes();
    assert!(
        pin_button_covers((window.0 + x, window.1 + y)),
        "the always-on-top button is the pin's own chrome"
    );

    // Card artwork (1, height / 2): no published button box -> false (press passes to the listing).
    assert!(
        !pin_button_covers((window.0 + 1, window.1 + height / 2)),
        "while the card's artwork is the listing's, not the chrome's"
    );

    stand_pin(previous_pin);
}

/// Band search field basics: a press on the pill focuses it (empty query, caret in, no row picked); typing
/// `m` filters `shown` by `PlaylistRow::name` stem substring (`[0, 2]`, row 1 hidden, scroll 0); arrows step
/// only visible positions (`step_the_pick`: picked None + showing hidden -> from scroll 0 + 1 -> row 2,
/// clamped there); `Esc` clears the query then blurs; band height is unchanged by the query.
/// WHY synthetic `PinStep` walk: `shown` is built from `PinStep.order`, so a known path list is needed to
/// assert row indices.
#[test]
fn a_query_in_the_bands_field_hides_the_rows_it_does_not_name() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of three sounds for the bands own search");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("an interlude.mp3"),
        folder.join("a last mixdown.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[1].clone();
    pin_playlist::toggle(&pin);
    let (band_top, band_height) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let window = pin.window_size();
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[1].clone(),
        from: sounds[1].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![0, 1, 2],
        "a band with no query draws the whole walk"
    );

    // Field rows `(field_top, field_bottom)` from `the_field_rows`: inside the band top and window height.
    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    assert!(
        field_top >= band_top && field_bottom <= window.1,
        "the field is drawn inside the window the band is in"
    );
    let field = (field_top + field_bottom) / 2;

    // Hover the pill (target true), run 14 x 20 ms ticks so slide reaches 1.0 (`SEARCH_SLIDE_MS` 200 ms),
    // then press: the pill takes presses only while `search_slide > 0.0`.
    assert!(
        unsafe { pin_playlist::hover(40, field) },
        "the hand reaches for the field"
    );
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(None),
        "the band holds no pick before the hand has pressed anything"
    );
    assert!(
        unsafe { pin_playlist::press(HWND::default(), 100, field, false) },
        "a press on the field is the band's rather than the card's"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some((String::new(), true)),
        "the press put the caret in an empty field and focused it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(None),
        "and a press on the field picks no row of the list"
    );

    // `WM_CHAR` road (`src/ui/preview_window/window_proc.rs` -> `type_into_the_search`): 'm' hides row 1
    // (stem "an interlude", no m); `shown == [0, 2]`, scroll resets to 0.
    pin_playlist::type_into_the_search('m');
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some(("m".to_string(), true)),
        "the character is the query's"
    );
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![0, 2],
        "only the names that hold the query are drawn"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, _, scroll)| scroll),
        Some(0),
        "and the band is scrolled to the first row it still draws"
    );

    // `playlist_step_pick` steps positions of `shown`: picked None + showing hidden -> from = scroll (0) + 1
    // -> position 1 -> row 2; second press clamps at the last visible position (row 2 again).
    assert!(
        pin_playlist::step_the_pick(1),
        "the band takes the arrow over it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(Some(2)),
        "the walk's third row, which is the second of the two the query lets through"
    );
    assert!(
        pin_playlist::step_the_pick(1),
        "and a second one is still the band's"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(Some(2)),
        "which holds on the last row in sight rather than stepping onto one the query hides"
    );

    // `Esc` -> `key_while_the_search_has_focus`: `clear_the_query()` then `let_the_field_go()` (focus off).
    assert!(
        pin_playlist::key_while_the_search_has_focus(VK_ESCAPE.0 as i32),
        "the field has the caret, so `Esc` is its"
    );
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![0, 1, 2],
        "the query was emptied and the whole walk is drawn again"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some((String::new(), false)),
        "and the field let the caret go"
    );
    assert!(
        !pin_playlist::key_while_the_search_has_focus(VK_BACK.0 as i32),
        "so the keys are the pin's again"
    );

    // Band height after Esc equals the height before the query: the pill floats over rows, it reserves no strip.
    let (_, after) =
        pin_playlist::pin_playlist_band(pin_state().expect("the pin").pin().expect("the pin"))
            .expect("the band");
    assert_eq!(
        after, band_height,
        "the band's height is the height it was given, query or no query"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Press outside the pill (here one row above the band) is not the band's (`press` returns false); in
/// production `pin_input::pinned_press_on` calls `pin_playlist::blur_the_search()` for a pin press the band
/// did not take: `search_focused` false, query text stays applied (`shown == [1]`).
/// A band bottom-edge drag (`edge.1 - 1` press -> `edge.1 + 40` drag) resizes via `snapped_playlist_height`
/// (whole rows): field bottom moves with the band (`grew > 0`, `grew % row == 0`), field height fixed.
#[test]
fn a_press_beside_the_field_blurs_it_and_leaves_the_query_it_typed() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds for a blur of the bands own search");
    let sounds = [folder.join("a shown.mp3"), folder.join("an interlude.mp3")];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });

    pin_playlist::type_into_the_search('i');
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![1],
        "the row the query does not name is hidden"
    );

    // One row above the band: not the band's (false); `blur_the_search` then drops the caret, keeping "i".
    let band_top = pin_state()
        .and_then(|pinned| pinned.pin().and_then(pin_playlist::pin_playlist_band))
        .map(|(top, _)| top)
        .expect("the band");
    assert!(
        !unsafe { pin_playlist::press(HWND::default(), 100, band_top - 1, false) },
        "a press above the band is the card's"
    );
    pin_playlist::blur_the_search();
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some(("i".to_string(), false)),
        "the query is the one the hand typed and the caret has gone"
    );
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![1],
        "and the list under the press is the list the query asked for"
    );

    // Field box before the band height drag (for the whole-row and fixed-height checks below).
    let field_rows = pin_playlist::the_field_rows().expect("the field");
    let edge = pin_state()
        .and_then(|pinned| pinned.pin().and_then(pin_playlist::pin_playlist_band))
        .map(|(top, height)| (top, top + height))
        .expect("the band");
    assert!(
        unsafe { pin_playlist::press(HWND::default(), 100, edge.1 - 1, false) },
        "a press on the band's bottom edge is the drag that sets its height"
    );
    assert!(
        unsafe { pin_playlist::drag(HWND::default(), 100, edge.1 + 40) },
        "and the drag that follows it is the band's"
    );
    assert!(unsafe { pin_playlist::release(HWND::default()) });

    // Press on the bottom edge strip (`edge.1 - 1`), drag to `edge.1 + 40`: travel 41 px, clamped and snapped
    // by `snapped_playlist_height`; the pill is anchored to the band bottom, so its rows move with it.
    let grown = pin_playlist::the_field_rows().expect("the field");
    // Snapped band height is whole rows: `grew % playlist_row_height(1.0) == 0`; field height unchanged.
    let grew = grown.1 - field_rows.1;
    let row = pin_chrome::playlist_row_height(1.0);
    assert!(
        grew > 0 && grew % row == 0,
        "the field's bottom moved with the band's last rows, by whole rows, not by {grew}"
    );
    assert_eq!(
        grown.1 - grown.0,
        field_rows.1 - field_rows.0,
        "and the field itself is the same height it was"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Drag inside the focused pill selects a byte range: press at `search_text_left + 1` places the caret
/// (anchor), drag to `search_text_left + 12` extends the selection (`pin_playlist::drag` `selecting` arm);
/// `selection` has `start < end`, query text unchanged, and Backspace deletes the selected bytes
/// (`text_find_field::Field::backspace`).
#[test]
fn a_press_carried_across_the_field_selects_the_range_it_crosses() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds for a range the bands own field takes");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("a last take.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    // Reach the pill and let it land (14 x 20 ms ticks > `SEARCH_SLIDE_MS` 200 ms) before pressing.
    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    assert!(
        unsafe { pin_playlist::hover(40, field) },
        "the hand reaches for the field"
    );
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }

    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });
    assert!(unsafe { pin_playlist::release(HWND::default()) });
    for character in "mixdown".chars() {
        pin_playlist::type_into_the_search(character);
    }
    assert_eq!(
        pin_playlist::the_selection_in_hand(),
        None,
        "a caret with nothing selected is no range"
    );

    // `text_left = layout.search_text_left` (query's first column); press +1, drag +12 inside "mixdown":
    // selection spans anchor -> drag end (`start < end`) and is not an edit of the query.
    let (text_left, _) = pin_playlist::the_field_text_columns().expect("a field on screen");
    assert!(unsafe { pin_playlist::press(HWND::default(), text_left + 1, field, false) });
    assert!(unsafe { pin_playlist::drag(HWND::default(), text_left + 12, field) });
    let selected = pin_playlist::the_selection_in_hand().expect("a range the hand crossed");
    assert!(selected.0 < selected.1, "a drag carries the two ends apart");
    assert_eq!(
        pin_playlist::the_query_in_hand().map(|(query, _)| query),
        Some("mixdown".to_string()),
        "and a drag over the text is a selection rather than an edit of it"
    );
    assert!(unsafe { pin_playlist::release(HWND::default()) });

    // Backspace with a selection cuts `query[..start] + query[end..]` instead of the char beside the caret.
    assert!(
        pin_playlist::key_while_the_search_has_focus(VK_BACK.0 as i32),
        "the field has the caret, so `Backspace` is its"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some((
            format!("{}{}", &"mixdown"[..selected.0], &"mixdown"[selected.1..]),
            true
        )),
        "the highlighted characters are the ones a backspace takes"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Double press in the pill selects via `text_find_field::Field::select_word`: first double press on "cute"
/// -> `Some((0, 4))`; a second double press on the same selection -> `select_all` `Some((0, 8))`; another
/// double press later in the line ("cat") selects that word only (shorter than the query).
#[test]
fn a_double_press_in_the_field_takes_its_word_and_the_second_one_the_whole_query() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds for a word the bands field takes");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("a last take.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    assert!(unsafe { pin_playlist::hover(40, field) });
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }

    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });
    assert!(unsafe { pin_playlist::release(HWND::default()) });
    for character in "cute cat".chars() {
        pin_playlist::type_into_the_search(character);
    }

    // Double press at `text_left + 1` (inside "cute"): `select_word` selects bytes 0..4.
    let (text_left, _) = pin_playlist::the_field_text_columns().expect("a field on screen");
    assert!(
        unsafe { pin_playlist::press(HWND::default(), text_left + 1, field, true) },
        "a second press of a pair is the field's"
    );
    assert_eq!(
        pin_playlist::the_selection_in_hand(),
        Some((0, 4)),
        "the word the press landed in, rather than the character under the pointer"
    );

    // Second double press on the same selection: `select_word` sees it equals the word -> whole line.
    assert!(unsafe { pin_playlist::press(HWND::default(), text_left + 1, field, true) });
    assert_eq!(
        pin_playlist::the_selection_in_hand(),
        Some((0, 8)),
        "a second double press on the word already taken takes the whole line"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some(("cute cat".to_string(), true)),
        "and a selection is not an edit of the query it is a range of"
    );

    // Double press further right ("cat"): selects that word only; widening applies only to the taken word.
    assert!(unsafe { pin_playlist::press(HWND::default(), text_left + 20, field, true) });
    let narrowed = pin_playlist::the_selection_in_hand().expect("a word the hand is on");
    assert!(
        narrowed.0 < narrowed.1 && narrowed.1 - narrowed.0 < "cute cat".len(),
        "a word of the query rather than the whole of it: {narrowed:?}"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Clear-x hit zone (`the_clear_button_columns` widened to `search_right` by `search_close_holds`) clears
/// the query only: `clear_the_query()` + `retarget_the_search()` keep `search_focused = true` and snap the
/// pill to slide 1.0; `shown` returns to `[0, 1, 2]`. The press arms no capture (`release` returns false).
#[test]
fn a_press_on_the_fields_clear_button_empties_it_and_leaves_the_field_in_sight() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of three sounds for the clear button of the bands field");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("an interlude.mp3"),
        folder.join("a last mixdown.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    assert!(unsafe { pin_playlist::hover(40, field) });
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }

    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });
    assert!(unsafe { pin_playlist::release(HWND::default()) });
    pin_playlist::type_into_the_search('m');
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![0, 2],
        "the query hides the row it does not name"
    );

    let (left, right) = pin_playlist::the_clear_button_columns().expect("a field on screen");
    assert!(
        unsafe { pin_playlist::press(HWND::default(), (left + right) / 2, field, false) },
        "a press on the × is the field's rather than a row's"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some((String::new(), true)),
        "the query is put back to nothing and the caret stays in the field"
    );
    assert_eq!(
        pin_playlist::the_rows_in_sight(),
        vec![0, 1, 2],
        "which is the whole walk again"
    );
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((1.0, true)),
        "and the field the hand is on is still in sight whole"
    );
    assert!(
        !unsafe { pin_playlist::release(HWND::default()) },
        "a press that cleared the query took no pointer, so there is no release to give back"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Stands `pin` with a `PinStep` of 40 synthetic sound paths (`0..40`; helper name says twelve, fixture is
/// 40) and builds the band rows; returns the paths. WHY synthetic walk: deterministic complete row list, no
/// disk probing or `read_dir` ordering.
fn a_walk_of_twelve_sounds(mut pin: PinnedPreview) -> Vec<PathBuf> {
    let folder = PathBuf::from("a folder of twelve sounds for the bands own slide");
    let sounds: Vec<PathBuf> = (0..40)
        .map(|at| folder.join(format!("a track {at:02} of the folder.mp3")))
        .collect();

    pin.path = sounds[0].clone();
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.clone(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    sounds
}

/// `pin_playlist::jump_the_pick(to_the_end)` over an open band: `End` -> picked `Some(last)`, `Home` ->
/// `Some(0)`; both return true (key consumed by the band) and leave `pin.path` unchanged (only `picked`
/// moves; `play_the_pick` is the show road).
#[test]
fn the_ends_of_a_band_that_is_up_are_its_first_row_and_its_last() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let sounds = a_walk_of_twelve_sounds(pin);
    let last = sounds.len() - 1;

    assert!(
        pin_playlist::jump_the_pick(true),
        "the band takes an `End` over it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(Some(last)),
        "and the row it picked is the last of the walk"
    );

    assert!(
        pin_playlist::jump_the_pick(false),
        "and a `Home` just the same"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(_, picked, _)| picked),
        Some(Some(0)),
        "which puts the pick on the first row of the walk"
    );

    // `pin.path` is still `sounds[0]`: moving the pick sends no `PinUpdate`.
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.path.clone())),
        Some(sounds[0].clone()),
        "the file on screen is the one the band was opened on"
    );

    // Cleanup: take the pin, close the band (`toggle`), restore the previous pin.
    if let Some(pin) = take_pin_for_a_test() {
        pin_playlist::toggle(&pin);
    }
    if let Some(previous) = previous_pin {
        stand_pin(Some(previous));
    }
}

/// Pointer-driven search pill (`PinPlaylist::search_slide` / `search_in_sight`): band opens parked (0.0);
/// hovering a row above the pill's reach sets `hovered` only; hovering the pill sets target true without
/// jumping (`slide` still 0.0), next tick animates part way; pointer leaving the band (hover at row 0) clears
/// the target but keeps `slide > 0.0`; 14 x 20 ms ticks (> `SEARCH_SLIDE_MS` 200 ms) snap `slide` to 0.0
/// exactly (`slide_the_search_by` snaps and returns false at rest).
#[test]
fn the_bands_field_slides_in_with_the_pointer_and_parks_when_it_goes() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of three sounds for the bands own slide");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("a middle take.mp3"),
        folder.join("a last mixdown.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    let (band_top, _) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(pin_playlist::refresh_the_rows(), "the band builds its rows");

    // Opens parked: `search_slide == 0.0`, `search_in_sight == false`; no pointer has asked for the pill.
    assert_eq!(
        pin_playlist::the_search_slide().map(|(slide, _)| slide),
        Some(0.0),
        "the field is out of sight until the pointer comes into the band"
    );

    // Row hover at `band_top + row / 2`: row 0 hovered, but `near` requires y >= `search_field_top -
    // playlist_reach` (16 logical px) -> wanted false; the reach region is the pill's rows + reach,
    // not all rows.
    let row = pin_chrome::playlist_row_height(1.0) / 2;
    let _ = unsafe { pin_playlist::hover(40, band_top + row) };
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(Some(0)),
        "a pointer on the band's first row is a hand on that row"
    );
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "and it asks for no field: the rows are what the hand is reading"
    );

    // Pill centre: `near` true -> `search_in_sight` true while `slide` stays 0.0 until the tick advances it.
    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    assert!(
        unsafe { pin_playlist::hover(40, (field_top + field_bottom) / 2) },
        "a pointer at the field's strip is the field's own"
    );
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, true)),
        "the field is wanted and has not travelled yet"
    );
    assert!(
        pin_playlist::slide_the_search_on(20),
        "and the tick after it moves it"
    );
    let (part_way, _) = pin_playlist::the_search_slide().expect("the field");
    assert!(
        part_way > 0.0 && part_way < 1.0,
        "a field on its way in is drawn part way rather than blinking, not at {part_way}"
    );

    // `hover(40, 0)` (above the band): row cleared, `pointer_in_reach` false, target false, `slide` held > 0.
    assert!(
        unsafe { pin_playlist::hover(40, 0) },
        "a pointer over the card is the band's answer that it is in it no longer"
    );
    let (held, wanted) = pin_playlist::the_search_slide().expect("the field");
    assert!(!wanted, "the pointer gone is the field no longer wanted");
    assert!(
        held > 0.0,
        "and it is not taken away where it stands: it has a way to go back"
    );

    // 14 ticks x 20 ms = 280 ms > `SEARCH_SLIDE_MS` (200 ms): `slide_the_search_by` snaps to 0.0
    // exactly, so a parked pill owes no repaint.
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "a parked field rests at nothing rather than a hair short of it"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Caret holds the pill open independent of the pointer: after press, `search_focused` true keeps
/// `search_in_sight` true through `the_pointer_has_left_the_band` (`set_the_hover` never changes focus).
/// Blink: `turn_the_caret_over` flips `CaretBlink::lit` (lit -> dark -> lit). `blur_the_search` returns true
/// and, with an empty query, target goes false and the slide animates home. A non-empty query keeps
/// `search_in_sight` true with no focus and no pointer (`retarget_the_search`: held = focused || trimmed
/// query non-empty; held snaps slide to 1.0); `blur` then returns false.
#[test]
fn a_caret_holds_the_field_open_and_a_press_is_what_lets_it_go() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of three sounds for a field held open");
    let sounds = [
        folder.join("a first mixdown.mp3"),
        folder.join("a middle take.mp3"),
        folder.join("a last mixdown.mp3"),
    ];

    let mut pin = sound_pin();
    pin.path = sounds[0].clone();
    pin_playlist::toggle(&pin);
    stand_pin(Some(pin));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(pin_playlist::refresh_the_rows(), "the band builds its rows");

    // Reach pill, let slide reach 1.0 (14 x 20 ms ticks), press: `search_focused = true`.
    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    assert!(
        unsafe { pin_playlist::hover(40, field) },
        "the hand reaches for the field"
    );
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((1.0, true)),
        "the field is in sight whole before a hand presses it"
    );
    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });

    // Pointer leaves band: `pointer_in_reach` false, but focus keeps the pill held at slide 1.0.
    let _ = pin_playlist::the_pointer_has_left_the_band();
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((1.0, true)),
        "a caret holds the field in sight with no pointer on it at all"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand().map(|(_, focused)| focused),
        Some(true),
        "and the caret is still the hand's"
    );

    // Caret blink: lit -> `turn_the_caret_over` -> dark -> `turn_the_caret_over` -> lit.
    assert!(
        pin_playlist::the_caret_is_lit(),
        "a field holding the caret draws its bar"
    );
    assert!(
        pin_playlist::turn_the_caret_over(),
        "the blink turns it over on its own interval"
    );
    assert!(
        !pin_playlist::the_caret_is_lit(),
        "so the bar is dark for a blink rather than always lit"
    );
    assert!(pin_playlist::turn_the_caret_over(), "and turns back");
    assert!(
        pin_playlist::the_caret_is_lit(),
        "which is the bar lit again"
    );

    // Blur (pin press / press elsewhere): empty query holds nothing -> target false, slide stays 1.0
    // until ticks bring it to 0.0.
    assert!(
        pin_playlist::blur_the_search(),
        "the field was holding the caret, and a press let it go"
    );
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((1.0, false)),
        "the caret has gone, so the field is wanted by nothing and starts back"
    );
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "a field nothing is holding rests at nothing"
    );

    // Type 'm' without focus: non-empty query holds the pill -> `search_in_sight` true, slide snapped to 1.0.
    pin_playlist::type_into_the_search('m');
    assert_eq!(
        pin_playlist::the_search_slide().map(|(_, wanted)| wanted),
        Some(true),
        "a query hiding rows is a field the hand has to be able to see and edit"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some(("m".to_string(), false)),
        "and the caret it was typed with is gone, which is the state the field is held in"
    );

    // `blur_the_search` returns false (no focus to take); 14 ticks leave the query-held pill at (1.0, true).
    assert!(
        !pin_playlist::blur_the_search(),
        "there is no caret to take"
    );
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((1.0, true)),
        "a query in the field keeps it in sight whatever the press and the pointer did"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Pill reach (`pin_playlist::hover_at_the_band`): `near` = x in `-reach..width + reach` and local y in
/// `search_field_top - reach..height + reach` (`playlist_reach`, 16 logical px); row hits require the band's
/// own rect (`x` in `0..width`, local in `0..height`) and nothing else.
/// Test: a row at band top asks nothing; 4 px below the window bottom (band bottom) is near -> returns true
/// (changed), `hovered` None, wanted true; `reach + 1` below is not near -> wanted false.
#[test]
fn a_pointer_near_the_band_reaches_for_its_field_and_is_on_no_row_of_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let (band_top, band_height) =
        pin_playlist::pin_playlist_band(&pin).expect("the band the hand just opened");
    let reach = pin_chrome::playlist_reach(pin.dpi as f32 / 96.0);
    stand_pin(Some(pin));
    pin_playlist::refresh_the_rows();

    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "the field is parked before the pointer comes near it"
    );

    // Row at band top (`band_top + 4`): above `search_field_top - reach` -> not near, wanted false.
    // (Rows inside the reach band near the pill bottom do ask for the pill.)
    let _ = unsafe { pin_playlist::hover(40, band_top + 4) };
    assert_eq!(
        pin_playlist::the_search_slide().map(|(_, wanted)| wanted),
        Some(false),
        "and a row of the list asks for no field"
    );

    // 4 px below the window's last row (= band bottom, band sits at window bottom): near -> hover
    // returns true (changed), wanted true, `hovered` None.
    assert!(
        unsafe { pin_playlist::hover(40, band_top + band_height + 4) },
        "a pointer beside the band is a change the band owes a paint for"
    );
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, true)),
        "the field is wanted by a hand that is only reaching for it"
    );
    assert_eq!(
        pin_playlist::the_band_in_hand().map(|(hovered, _, _)| hovered),
        Some(None),
        "and the hand is on no row of the band, which is its own rect and nothing beside it"
    );

    // `reach + 1` below the band bottom: outside near -> wanted false (returns true: state changed).
    assert!(
        unsafe { pin_playlist::hover(40, band_top + band_height + reach + 1) },
        "a pointer past the reach is a change of its own"
    );
    assert_eq!(
        pin_playlist::the_search_slide().map(|(_, wanted)| wanted),
        Some(false),
        "and the field is wanted by nothing out there"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// The pill floats over the last rows (`paint_search`, no reserved strip); with `search_slide == 0.0` a press
/// inside its rows is a row press: no caret (`query == ("", false)`), `picked` is a row of the walk and
/// `(under_the_field - band_top) / row >= picked` (assertion is >=, not ==; `rows_top` pad shifts it).
#[test]
fn a_press_under_a_parked_field_is_a_press_on_the_row_it_falls_on() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let sounds = a_walk_of_twelve_sounds(pin);

    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "the field is parked before the press"
    );

    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let under_the_field = field_top + 2;
    assert!(
        under_the_field < field_bottom,
        "the press is inside the field's own rows"
    );
    assert!(
        unsafe { pin_playlist::press(HWND::default(), 100, under_the_field, false) },
        "a press in the band is the band's"
    );
    assert_eq!(
        pin_playlist::the_query_in_hand(),
        Some((String::new(), false)),
        "and it puts no caret in a field that is not on the screen"
    );

    // Picked row at/before the press offset (`>=` assertion below); walk row exists.
    let picked = pin_playlist::the_band_in_hand()
        .and_then(|(_, picked, _)| picked)
        .expect("the row the press fell on");
    let row = pin_chrome::playlist_row_height(1.0);
    let (top, _) =
        pin_playlist::pin_playlist_band(pin_state().expect("the pin").pin().expect("the pin"))
            .expect("the band");
    assert!(
        (under_the_field - top) / row >= picked as i32,
        "the row the press picked is the row it fell on, and the field is drawn over it"
    );
    assert!(
        sounds.get(picked).is_some(),
        "and it is a row of the walk the band is showing"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Press elsewhere blurs the pill through the tick: the pin normally takes no activation, so outside presses
/// never arrive as window messages; the low-level mouse hook counts them (`app::seam::note_a_press_elsewhere`
/// -> `PRESSES_ELSEWHERE`), and `the_tick_is_owed_a_repaint` calls `blur_the_search` when the count advanced
/// and `search_has_focus()`. Empty query -> target false, `slide` starts animating home from > 0.
#[test]
fn a_press_on_another_window_lets_the_caret_go() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let _sounds = a_walk_of_twelve_sounds(pin);

    // Reach pill, land it, press: `search_focused = true`, then pointer leaves the band (focus stays).
    let (field_top, field_bottom) =
        pin_playlist::the_field_rows().expect("a band with its field on screen");
    let field = (field_top + field_bottom) / 2;
    let _ = unsafe { pin_playlist::hover(40, field) };
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert!(unsafe { pin_playlist::press(HWND::default(), 100, field, false) });
    let _ = pin_playlist::the_pointer_has_left_the_band();
    assert_eq!(
        pin_playlist::the_query_in_hand().map(|(_, focused)| focused),
        Some(true),
        "the caret holds until something is pressed"
    );

    // Outside press: hook increments the count; `the_tick_is_owed_a_repaint` sees it changed and blurs.
    crate::app::seam::note_a_press_elsewhere();
    let _ = pin_playlist::the_tick_is_owed_a_repaint();
    assert_eq!(
        pin_playlist::the_query_in_hand().map(|(_, focused)| focused),
        Some(false),
        "the press on another window is what takes the caret"
    );
    let (held, wanted) = pin_playlist::the_search_slide().expect("the field");
    assert!(
        !wanted,
        "and with nothing typed into it the field is wanted by nothing"
    );
    assert!(
        held > 0.0,
        "so it is on its way back rather than taken away where it stands"
    );

    // 14 x 20 ms ticks (> `SEARCH_SLIDE_MS`) bring the unheld pill to rest at (0.0, false).
    for _ in 0..14 {
        pin_playlist::slide_the_search_on(20);
    }
    assert_eq!(
        pin_playlist::the_search_slide(),
        Some((0.0, false)),
        "a field nothing holds rests at nothing"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// `refresh_the_rows` after a band pick keeps the scroll: a walk update changes `showing` (not the order), so
/// `moved == false` and `keep_the_selection_in_sight` runs (minimal scroll; scroll stays when showing/picked
/// are in sight). Asserts `scroll_after != 0`, `scroll_after == scroll_before`, `picked_after == Some(picked)`.
#[test]
fn a_pick_leaves_the_band_scrolled_where_the_hand_left_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let sounds = a_walk_of_twelve_sounds(pin);

    // `step_the_notches_for_a_test(-1200)`: raw wheel delta, negative scrolls down (`rows = notches *
    // pin_chrome::PLAYLIST_WHEEL_ROWS / WHEEL_DELTA`, `scroll - rows`); -1200 = 10 notches down.
    assert!(
        pin_playlist::step_the_notches_for_a_test(-1200),
        "the wheel is the band's"
    );
    let (_, scrolled) = pin_playlist::the_rows_and_scroll();
    assert!(
        scrolled > 0,
        "the band is scrolled down before the pick, and it is at {scrolled}"
    );

    // One Down arrow: `step_the_pick(1)` moves `picked` from row 0 to row 1 in `shown`.
    assert!(
        pin_playlist::step_the_pick(1),
        "the band takes the arrow over it"
    );
    let picked = pin_playlist::the_band_in_hand()
        .and_then(|(_, picked, _)| picked)
        .expect("a row the arrow picked");

    // Snapshot `(hovered, picked, scroll)` before the reconcile: `picked` equals the arrow's pick.
    let (_, picked_before, scroll_before) = pin_playlist::the_band_in_hand().expect("the band");
    assert_eq!(
        picked_before,
        Some(picked),
        "the band's pick is the arrow's"
    );

    // Simulate the pick's walk update: pin.path = sounds[picked], `PinStep` re-anchored on it
    // (`at`/`from`/`progress`), then `refresh_the_rows()` reconciles rows (production road:
    // `src/ui/preview_window/requests.rs::show_pinned_file` -> loop -> `refresh_the_rows`).
    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.path = sounds[picked].clone();
        }
    }
    stand_pin_walk(Some(PinStep {
        at: sounds[picked].clone(),
        from: sounds[picked].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.clone(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the pin walked, so the band reconciles the rows"
    );

    // Reconcile result: scroll not reset to 0, equal to `scroll_before`, and `picked` preserved.
    let (_, picked_after, scroll_after) = pin_playlist::the_band_in_hand().expect("the band");
    assert_ne!(
        scroll_after, 0,
        "a pick on a row down the list does not scroll the band back to its top"
    );
    assert_eq!(
        scroll_after, scroll_before,
        "and the band is scrolled where the hand left it"
    );
    assert_eq!(
        picked_after,
        Some(picked),
        "the pick survived the reconciliation of rows"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Camera-followed walk step (Preview Settings -> Audio -> Pin Mode -> Playlist -> Camera Follows on Seek,
/// default true): `pin_walk::take_pin_pick` sets `STEPPED` (`the_camera_follows_the_walk`); on reconcile
/// `refresh_the_rows` sees `showing_moved && stepped` and calls `park_the_showing_row` only when
/// `the_showing_row_is_in_sight` is false -> `the_row_a_band_opens_on(rows, showing, visible)` (centres,
/// clamped at both ends).
/// Only `scroll` moves: `shown` order, `picked` and the walk stay as they were (a step is not a band pick).
#[test]
fn a_walk_step_puts_the_band_on_the_file_it_landed_on() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let pin = sound_pin();
    pin_playlist::toggle(&pin);
    let sounds = a_walk_of_twelve_sounds(pin);

    // `visible` rows from `pin_chrome::playlist_layout(width, playlist_band_height(pin), scale, 0).visible`.
    let visible = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let (width, _) = pin.window_size();
            Some(
                pin_chrome::playlist_layout(
                    width,
                    pin_playlist::playlist_band_height(pin),
                    pin.dpi as f32 / 96.0,
                    0,
                )
                .visible
                .max(0) as usize,
            )
        })
        .expect("a pin up");
    let (rows_before, scroll_before) = pin_playlist::the_rows_and_scroll();

    // Simulated walk step as the loop does it: pin.path/walk set to `sounds[landed]`, `STEPPED` set
    // (`the_camera_follows_the_walk`), then `refresh_the_rows` reconciles. Production sets `STEPPED` in
    // `src/ui/preview_window/pin_walk.rs::take_pin_pick`.
    let step_to = |landed: usize| {
        if let Some(mut state) = pin_state() {
            if let Some(pin) = state.pin_mut() {
                pin.path = sounds[landed].clone();
            }
        }
        stand_pin_walk(Some(PinStep {
            at: sounds[landed].clone(),
            from: sounds[landed].clone(),
            direction: 1,
            to_the_end: None,
            order: sounds.clone(),
            missed: 0,
            shuffle: false,
            progress: landed,
            anchor: Some(crate::formats::routing::NavCategory::Audio),
        }));
        pin_playlist::the_camera_follows_the_walk();
        assert!(
            pin_playlist::refresh_the_rows(),
            "the pin walked, so the band reconciles the rows"
        );
    };

    // Row 30 (`40 * 3 / 4`) is far outside the band, which opened on row 0: the camera must move.
    let landed = sounds.len() * 3 / 4;
    step_to(landed);

    let (rows_after, scroll_after) = pin_playlist::the_rows_and_scroll();
    assert_eq!(
        (rows_after, scroll_after),
        (
            rows_before,
            pin_playlist::the_row_a_band_opens_on(sounds.len(), landed, visible)
        ),
        "the same rows, with the file the walk landed on at the middle of the band"
    );
    assert_ne!(
        scroll_after, scroll_before,
        "and the camera is not left where it was over the file the pin walked off"
    );

    // Step to row 29: it is in sight at the last scroll, so `the_showing_row_is_in_sight` returns true and
    // `park_the_showing_row` is skipped (scroll unchanged).
    step_to(landed - 1);
    assert_eq!(
        pin_playlist::the_rows_and_scroll().1,
        scroll_after,
        "a step onto a row in sight costs the band no scroll"
    );

    // With `config.pin_mode_audio_camera_follows = false`, `stepped` is false: `keep_the_selection_in_sight`
    // scrolls minimally (row 2 -> scroll 2, top edge), not centred (`the_row_a_band_opens_on`).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_camera_follows = false;
    }
    step_to(2);
    let scrolled_with_the_row_off = pin_playlist::the_rows_and_scroll().1;
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_camera_follows = true;
    }
    assert_eq!(
        scrolled_with_the_row_off, 2,
        "with the row off, a step shows the row at the band's edge rather than at its middle"
    );
    assert_ne!(
        scrolled_with_the_row_off,
        pin_playlist::the_row_a_band_opens_on(sounds.len(), 2, visible),
        "which is not the row the camera would be parked on"
    );

    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// Right-click row naming (`pin_playlist::name_the_row_a_menu_is_over`): a press on band row 1 sets `named`
/// (`ROW_NAMED_WASH`), so `pin_menu::open_pinned_row()` (the file the card's three hand-off rows act on:
/// `Open in Default App`, `Open With...`, `Open Path`) returns `sounds[1]`, not the pinned `sounds[0]`.
/// A press on the band pad (`band_top + 1`) clears `named` (`the_file_a_menu_named() == None`), and
/// `open_pinned_row()` falls back to `pinned_path()`.
#[test]
fn a_right_click_over_a_row_names_the_file_the_card_s_menu_is_about() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds a menu is asked about");
    let sounds = [folder.join("a.mp3"), folder.join("b.mp3")];

    // Walk of two files, pin showing row 0: row 1 is a non-pinned file, so the assertions distinguish the
    // named row from `pinned_path()`.
    let mut standing = sound_pin();
    standing.path = sounds[0].clone();
    pin_playlist::toggle(&standing);
    stand_pin(Some(standing));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(
        pin_playlist::refresh_the_rows(),
        "the band builds the rows of the walk"
    );

    // Window created at the pin's `window_box()` so screen points map to window points:
    // `the_point_in_the_window(hwnd, at)` (GetClientRect + ScreenToClient) converts the right-click point.
    let (window, band, row) = pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                (
                    pin.window_box(),
                    pin_playlist::pin_playlist_band(pin),
                    pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0),
                )
            })
        })
        .expect("the pin the test stood up");
    let (band_top, _) = band.expect("the band the hand just opened");
    let hwnd = unsafe {
        a_window_of_the_suite(WINDOW_EX_STYLE::default(), w!("STATIC"), WS_POPUP, window)
    };

    // Row 1's centre in screen coords: (window.0 + 40, window.1 + band_top + row + row / 2).
    let at = (window.0 + 40, window.1 + band_top + row + row / 2);
    assert!(
        pin_playlist::name_the_row_a_menu_is_over(hwnd, Some(at)),
        "the row under the press is a row the band was not washing before"
    );
    assert_eq!(
        pin_playlist::the_row_a_menu_named(),
        Some(1),
        "and it is the second row of the walk"
    );
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().and_then(pin_playlist::pin_playlist_band))
            .is_some(),
        "the band is still up, so the row is one the card's rows are about"
    );
    assert_eq!(
        open_pinned_row(),
        Some(sounds[1].clone()),
        "the file the menu hands anywhere is the row it is standing over, not the one playing"
    );

    // Band pad above the first row (`local = 1 < rows_top = pad`): `named_row_at_the_band` -> None ->
    // `forget_the_row_a_menu_named` (returns true, wash cleared); `open_pinned_row` -> `pinned_path()`.
    assert!(
        pin_playlist::name_the_row_a_menu_is_over(
            hwnd,
            Some((window.0 + 40, window.1 + band_top + 1))
        ),
        "the wash comes off a row the hand is no longer over"
    );
    assert_eq!(
        pin_playlist::the_file_a_menu_named(),
        None,
        "a press on the pad names no row"
    );
    assert_eq!(
        open_pinned_row(),
        pinned_path(),
        "and the file the card's rows would hand over is the pin's own, which is what the pin is\
         showing rather than a row of the band"
    );

    unsafe { put_away_a_window_of_the_suite(hwnd) };
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}

/// The named band row is the menu panel's mark: `pin_menu::open_pin_menu` sets it via
/// `name_the_row_a_menu_is_over(hwnd, Some((x, y)))`; every menu exit clears it via
/// `pin_playlist::forget_the_row_a_menu_named` (`close_pin_menu`, `take_pin_menu_dismiss`, card row
/// press/hand-off release). Test: open -> `named == Some(1)`; `close_pin_menu` -> `None`.
#[test]
fn the_row_a_menu_named_goes_away_with_the_menu() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let folder = PathBuf::from("a folder of two sounds a menu is put away over");
    let sounds = [folder.join("a.mp3"), folder.join("b.mp3")];

    let mut standing = sound_pin();
    standing.path = sounds[0].clone();
    pin_playlist::toggle(&standing);
    stand_pin(Some(standing));
    stand_pin_walk(Some(PinStep {
        at: sounds[0].clone(),
        from: sounds[0].clone(),
        direction: 1,
        to_the_end: None,
        order: sounds.to_vec(),
        missed: 0,
        shuffle: false,
        progress: 0,
        anchor: Some(crate::formats::routing::NavCategory::Audio),
    }));
    assert!(pin_playlist::refresh_the_rows(), "the band's rows");

    let (window, band, row) = pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                (
                    pin.window_box(),
                    pin_playlist::pin_playlist_band(pin),
                    pin_chrome::playlist_row_height(pin.dpi as f32 / 96.0),
                )
            })
        })
        .expect("the pin the test stood up");
    let (band_top, _) = band.expect("the band");

    // `open_pin_menu` names the row under the press point (screen px -> client point -> row 1);
    // `close_pin_menu` clears it (`forget_the_row_a_menu_named`).
    let hwnd = unsafe {
        a_window_of_the_suite(WINDOW_EX_STYLE::default(), w!("STATIC"), WS_POPUP, window)
    };
    let at = (window.0 + 40, window.1 + band_top + row + row / 2);
    unsafe { open_pin_menu(hwnd, at.0, at.1, PinMenuPage::Chrome) };
    assert_eq!(
        pin_playlist::the_row_a_menu_named(),
        Some(1),
        "the menu named the row it was opened over"
    );

    unsafe { close_pin_menu(hwnd) };
    assert_eq!(
        pin_playlist::the_row_a_menu_named(),
        None,
        "and the mark goes with the menu"
    );

    unsafe { put_away_a_window_of_the_suite(hwnd) };
    let opened = pin_state().and_then(|pinned| pinned.pin().map(pin_playlist::toggle));
    assert!(opened.is_some(), "the pin the test stood up");
    stand_pin(previous_pin);
}
