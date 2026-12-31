use super::*;

// Drains `PIN_BOX_REQUEST`; helper in `src/ui/preview_window/tests/pin_input.rs`, shared with
// `src/ui/preview_window/tests/ws_k_chrome_nav.rs`.
use super::pin_input::take_relayout_request;

// WS-L: state beside the pin a swap must take up with. The original report (a placeholder left
// in the video area after a press interrupted a step) lost its placeholder with the park road
// (`ARCHITECTURE.md` §"The film road"); two claims survive:
// - `PIN_BOX_REQUEST` belongs to the file that wrote it, not the file swapping in;
// - a click in the picture is not a click on a caption button (`Previous`/`Next`).

/// Banded (caption + transport strips) video pin, 720 px wide, playing from `from` s: caption
/// carries its whole row (9 kinds x 46 px; `button_boxes` drops Previous/Next first as it shrinks).
fn wide_banded_video_pin(content: ScreenRegion, from: f64) -> PinnedPreview {
    PinnedPreview {
        path: PathBuf::from("ws-l-take-up.mkv"),
        hover_facts: None,
        info: PinInfo::default(),
        content,
        bound: Some(400),
        zoom: None,
        restore: None,
        dpi: 96,
        screen_height: TEST_SCREEN_HEIGHT,
        audio_scale: None,
        transport_bar: true,
        transport_live: true,
        frame: PinFrame::Shaped,
        overlay: false,
        hides_chrome: false,
        caption: pinned_caption_height(96, Some(MediaType::Video)),
        chrome: PinChrome::always(),
        collapsed: false,
        bubble_pause: None,
        bubble_run: false,
        hovered: None,
        pressed: None,
        last_press: None,
        tooltip: PinTooltip::default(),
        dragging: None,
        transport: {
            let mut transport = PinTransport::default();
            transport.begun(from, true, false);
            transport.duration = Some(200.0);
            transport
        },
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
    }
}

/// Stands a `MediaType::Video` loading `MediaData` in `CURRENT_MEDIA` with ffplay available
/// and mpv absent (FFmpeg route); returns the previous media for `restore`.
fn stand_video_media() -> Option<MediaData> {
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }
    previous
}

fn restore_media(previous: Option<MediaData>) {
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous;
    }
}

fn restore(
    previous_pin: Option<PinnedPreview>,
    previous_pid: u32,
    previous_media: Option<MediaData>,
) {
    stand_mpv_in(None);
    stand_ffplay_in(None);
    clear_pending_pinned_relaunch();
    clear_restart_count();
    take_relayout_request();
    take_pin_command();
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    restore_media(previous_media);
}

/// Current `PIN_BOX_REQUEST` without taking it: `take_relayout_request` would spend the value
/// the later assertion reads.
fn the_relayout_request() -> Option<ScreenRegion> {
    PIN_BOX_REQUEST.lock().ok().and_then(|request| *request)
}

/// Midpoint of `pin.content` (used directly as a client point; inside the media band for this
/// fixture), asserted off every resize edge, so the press is the media Move handle
/// (`src/ui/preview_window/pin_input.rs::pinned_press_on`).
fn a_media_point() -> (i32, i32) {
    let content = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin is up");
    let (x, y) = ((content.0 + content.2) / 2, (content.1 + content.3) / 2);
    assert!(
        pin_state().is_some_and(|pinned| {
            pinned
                .pin()
                .is_some_and(|pin| pin.resize_edge(x, y).is_none())
        }),
        "the middle of the band is not a resize edge"
    );
    (x, y)
}

/// `PinnedPreview::pressed`: caption button armed by the last press, if any.
fn the_pressed_button() -> Option<pin_chrome::CaptionButton> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.pressed))
}

/// A press in the media band arms no caption button: `pinned_press_on` reaches the caption arm
/// only when `y < caption.height`, and `Previous`/`Next` sit in that strip. `a_media_point` is
/// off every resize edge, so the press is the Move handle and queues no `PinCommand`.
#[test]
fn a_band_click_is_never_a_caption_button() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 820, 620);
    stand_pin(Some(wide_banded_video_pin(content, 30.0)));
    take_pin_command();

    let (x, y) = a_media_point();
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a click in the picture is the window's to carry"
    );
    assert_eq!(
        the_pressed_button(),
        None,
        "and it arms no caption button: `Previous` and `Next` live in the strip above the band, \
         which is the whole of what keeps a click in the video area off them"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "so no file step is asked for by a click in the picture"
    );
    with_pin(|pin| pin.dragging = None);

    restore(previous_pin, previous_pid, previous_media);
}

/// A box request belongs to the file that made it: `finish_pin_drag` on a Resize writes
/// `PIN_BOX_REQUEST`; `src/ui/preview_window/pin_playback.rs::reconcile_swap_take_up` ->
/// `drain_pin_box_request` clears it before the loop turns it into `PreviewMessage::PinBox`.
#[test]
fn a_box_request_made_before_a_swap_is_not_replayed_after_it() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 820, 620);
    stand_pin(Some(wide_banded_video_pin(content, 30.0)));
    take_relayout_request();
    take_pin_command();
    clear_pending_pinned_relaunch();
    clear_restart_count();

    // Arm the resize drag directly instead of `pinned_press`/`begin_pin_drag`: that road uses
    // `Win32PinWindow` (live cursor/window box, capture on a stand-in HWND). `finish_pin_drag`
    // only needs `pin.dragging` with `PinDragAction::Resize`; `carried` = `(i32::MIN, i32::MIN)`.
    with_pin(|pin| {
        pin.dragging = Some(PinDrag {
            from: (0, 0),
            window: content,
            action: PinDragAction::Resize(PinResize {
                left: false,
                top: false,
                right: true,
                bottom: true,
            }),
            delivered: true,
            carried: (i32::MIN, i32::MIN),
        });
    });
    let window = a_window_at(content);
    assert!(
        finish_pin_drag(HWND(0x1000 as *mut _), &window),
        "the hand lets go of the corner"
    );
    assert_eq!(
        the_relayout_request(),
        Some(content),
        "so the resize asked for its media at the box it settled on"
    );

    // Swap take-up: `install_pinned_media` runs `reconcile_swap_take_up` first; called
    // directly here.
    reconcile_swap_take_up();

    assert_eq!(
        take_relayout_request(),
        None,
        "so the box request is gone with the file that made it: a `PinBox` replayed against the \
         file that replaced this one lays that file out at this one's rect"
    );

    restore(previous_pin, previous_pid, previous_media);
}
