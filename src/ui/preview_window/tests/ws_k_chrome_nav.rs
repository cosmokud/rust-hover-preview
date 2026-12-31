use super::*;

// `ReleaseCapture` stand-in: reproduces the synchronous `WM_CAPTURECHANGED` re-entry into
// `pin_capture_lost` on the release roads (see
// `src/ui/preview_window/tests/pin_input.rs::CapturingWindow`).
use super::pin_input::CapturingWindow;

// Coverage: capture discipline (a press that arms nothing claims nothing), swap reconcile
// (`reconcile_swap_take_up`), chrome raised by a file step, and the player window's mouse
// transparency. INVARIANT: a gesture never asks anything of a player
// (see `src/ui/preview_window/pin_drag.rs::begin_pin_drag`).

/// Playing overlay video pin: transport begun at `from` s (playing, not held; UNIT: seconds),
/// duration 200 s, subtitle track 2, volume level 40 / `playing_at` 40, `PinChrome::always()`,
/// no transport bar.
fn playing_pin(content: ScreenRegion, from: f64) -> PinnedPreview {
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("ws-k-chrome-nav.mkv");
    pin.transport.begun(from, true, false);
    pin.transport.duration = Some(200.0);
    pin.transport.subtitle = Some(2);
    pin.volume.level = 40;
    pin.volume.playing_at = 40;
    pin
}

/// Video pin with banded chrome (`hides_chrome: false`, `PinChrome::always()`, `transport_bar:
/// true`, transport live): caption above the media, bar below it, for the bar's own tests
/// independent of the kind's real overlay chrome.
fn banded_video_pin(content: ScreenRegion, from: f64) -> PinnedPreview {
    PinnedPreview {
        path: PathBuf::from("ws-k-chrome-nav.mkv"),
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

/// Stands a `MediaType::Video` loading media in `CURRENT_MEDIA` and forces FFmpeg's-player route
/// (`stand_ffplay_in(Some(true))`, engine `Ffmpeg`, `stand_mpv_in(Some(false))`): with mpv
/// installed the default engine would pick mpv, whose box change moves its window instead of the
/// relaunch FFmpeg's player takes. Returns the previous media for `restore_media`.
fn stand_video_media() -> Option<MediaData> {
    stand_ffplay_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, true)));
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
    stand_video_engine_in(None);
    clear_pending_pinned_relaunch();
    clear_restart_count();
    stand_pin(previous_pin);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    restore_media(previous_media);
}

/// State effects of an end-of-road relaunch without a real player: stores `VIDEO_PID = pid`,
/// records a pending relaunch tagged with `current_pinned_generation()` (no generation bump), and
/// writes the transport via `PinTransport::begun(from, true, holding)`.
fn fake_end_relaunch(pid: u32, from: f64, holding: bool) {
    VIDEO_PID.store(pid, Ordering::SeqCst);
    note_pinned_relaunch(pid);
    update_pin_transport(|transport| transport.begun(from, true, holding));
}

/// Middle of a banded pin's transport bar, asserted via `pin_chrome::transport_part_at` to be
/// `TransportPart::Seek` (not Play/Volume); tests avoid reproducing the bar's layout arithmetic.
fn seek_track_point() -> (i32, i32) {
    let bar = pinned_transport_geometry().expect("a banded pin has a bar");
    let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
    assert_eq!(
        pin_chrome::transport_part_at(bar.shape(), x, y - bar.top),
        Some(pin_chrome::TransportPart::Seek),
        "the middle of the bar is the seek track"
    );
    (x, y)
}

/// Armed state snapshot on the standing pin: `(caption/transport button pressed, transport seek
/// aim, drag, volume knob drag)`.
fn armed() -> (bool, Option<f64>, bool, bool) {
    pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                (
                    pin.pressed.is_some() || pin.transport.pressed.is_some(),
                    pin.transport.seeking,
                    pin.dragging.is_some(),
                    pin.volume.dragging,
                )
            })
        })
        .unwrap_or((false, None, false, false))
}

/// Real hidden window of this thread used to hold pointer capture: the last-resort release
/// (`src/ui/preview_window/pin_geometry.rs::release_pin_capture`) checks `GetCapture() == hwnd`,
/// so a fake window would test the guard instead of the release.
///
/// GOTCHA: never shown (`WS_POPUP`, 4x4); class `RustHoverPreviewTestWindow` uses `DefWindowProcW`.
/// Registered once per process (`OnceLock`) because registering the same class name twice is
/// refused.
fn a_real_hidden_window() -> HWND {
    use windows::Win32::UI::WindowsAndMessaging::{RegisterClassExW, WINDOW_EX_STYLE, WNDCLASSEXW};

    static CLASS: std::sync::OnceLock<()> = std::sync::OnceLock::new();
    CLASS.get_or_init(|| unsafe {
        let _ = RegisterClassExW(&WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(a_procedure_of_its_own),
            hInstance: GetModuleHandleW(None).unwrap_or_default().into(),
            lpszClassName: w!("RustHoverPreviewTestWindow"),
            ..Default::default()
        });
    });

    unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0),
            w!("RustHoverPreviewTestWindow"),
            w!(""),
            WS_POPUP,
            0,
            0,
            4,
            4,
            None,
            None,
            None,
            None,
        )
    }
    .expect("a window of this thread's own")
}

/// Window procedure for `RustHoverPreviewTestWindow`: `DefWindowProcW` only; the window exists
/// solely to be named by `GetCapture` and released.
unsafe extern "system" fn a_procedure_of_its_own(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    DefWindowProcW(hwnd, msg, wparam, lparam)
}

/// CONTRACT: `window_proc`'s `WM_LBUTTONUP` last resort calls `release_pin_capture(hwnd)`, which
/// returns capture from a window no arm owns (only when `GetCapture() == hwnd`). With
/// `PinState::Down`, `pinned_release` is skipped; text scroll drag and selection are cleared here,
/// so the last resort is the only capture writer on this road.
///
/// The only test in this file that stands a real window, because it is the only one that must.
#[test]
fn a_release_no_arm_owns_gives_the_pointer_back() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    // No pin up (watchdog/teardown state): window_proc skips pinned_release; clear text scroll
    // drag and selection so only the last-resort release_pin_capture can touch capture.
    stand_pin(None);
    set_text_scroll_dragging(false);
    let _ = end_text_selection();

    let hwnd = a_real_hidden_window();
    unsafe {
        SetCapture(hwnd);
        assert_eq!(
            GetCapture(),
            hwnd,
            "this window is holding the pointer before the release: every mouse message on the \
             desktop is arriving here rather than at whatever it was aimed at"
        );

        window_proc(hwnd, WM_LBUTTONUP, WPARAM(0), LPARAM(0));

        assert_eq!(
            GetCapture().0,
            std::ptr::null_mut(),
            "and it is holding nothing after it: a release no arm owns is still the end of a \
             press, and the pointer goes back to the desktop"
        );

        // Second cycle: hwnd re-takes capture and the same release returns it again, so the
        // last resort is repeatable; the GetCapture() == hwnd guard itself lives in the release.
        SetCapture(hwnd);
        window_proc(hwnd, WM_LBUTTONUP, WPARAM(0), LPARAM(0));
        assert_eq!(
            GetCapture().0,
            std::ptr::null_mut(),
            "and a release that finds nothing owned takes nothing, having already let go"
        );
    }

    stand_pin(previous_pin);
    restore_media(previous_media);
}

/// Banded video pin with a 700-px content box, wide enough for the caption's whole row.
/// `pin_chrome::button_boxes` keeps a suffix of `caption_button_kinds` (46 px per button at
/// 96 DPI, `src/text/pin_chrome/caption.rs::BUTTON_PIXELS`), dropping from the left (`Previous`
/// first, then `Next`); a narrower pin would lose the walk buttons and caption questions would
/// land on window-control buttons instead.
fn wide_banded_video_pin(content: ScreenRegion, from: f64) -> PinnedPreview {
    banded_video_pin((content.0, content.1, content.0 + 700, content.3), from)
}

/// Caption-local point of `kind` on the standing pin's caption, found through
/// `pin_chrome::button_at` (not by reproducing its arithmetic) and skipping points that
/// `PinnedPreview::resize_edge` claims. WHY: `pinned_press_on` asks the frame edge before the
/// caption on framed pins, so the strip's top/left/right resize bands would start a resize.
pub(super) fn a_caption_button_point(kind: pin_chrome::CaptionButton) -> (i32, i32) {
    let caption = pinned_caption_geometry().expect("a pin with a caption above it");
    let framed = caption.frame != PinFrame::None;

    (0..caption.height)
        .flat_map(|y| (0..caption.width).map(move |x| (x, y)))
        .find(|(x, y)| {
            pin_chrome::button_at(
                *x,
                *y,
                caption.width,
                caption.height,
                caption.dpi,
                framed,
                caption.full_mode_offered,
            ) == Some(kind)
                && !pin_state().is_some_and(|pinned| {
                    pinned
                        .pin()
                        .is_some_and(|pin| pin.resize_edge(*x, *y).is_some())
                })
        })
        .unwrap_or_else(|| panic!("this caption draws no {kind:?} a hand can reach"))
}

/// Point on a named transport-bar part of the standing pin (middle row of the bar), found via
/// `pin_chrome::transport_part_at` like `seek_track_point`; used for `TransportPart::Volume`,
/// which is a bar part rather than a caption button.
fn a_transport_part_point(part: pin_chrome::TransportPart) -> (i32, i32) {
    let bar = pinned_transport_geometry().expect("a banded pin has a bar");
    let y = bar.top + bar.height / 2;

    (0..bar.width)
        .map(|x| (x, y))
        .find(|(x, y)| pin_chrome::transport_part_at(bar.shape(), *x, *y - bar.top) == Some(part))
        .unwrap_or_else(|| panic!("this bar draws no {part:?} to press"))
}

/// Caption button currently armed on the standing pin (`PinnedPreview::pressed`).
fn the_pressed_button() -> Option<pin_chrome::CaptionButton> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.pressed))
}

/// CONTRACT: each caption button (Previous, Next, Minimize, Maximize, Close) arms `pin.pressed`
/// on press (taking capture) and asks its `PinCommand` on release (returning capture).
///
/// WHY `CapturingWindow`: on the machine `ReleaseCapture` synchronously re-enters
/// `pin_capture_lost` (`WM_CAPTURECHANGED`), which clears `pin.pressed`; an earlier release arm
/// that let go of the pointer would drop the press before the caption arm reads it and make every
/// caption button a no-op. The adapter reproduces that re-entrancy rather than recording only.
#[test]
fn every_caption_button_asks_its_command_on_a_press_and_a_release() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    for (kind, command) in [
        (
            pin_chrome::CaptionButton::Previous,
            PinCommand::PreviousFile,
        ),
        (pin_chrome::CaptionButton::Next, PinCommand::NextFile),
        (pin_chrome::CaptionButton::Minimize, PinCommand::Minimize),
        (pin_chrome::CaptionButton::Maximize, PinCommand::Maximize),
        (pin_chrome::CaptionButton::Close, PinCommand::Close),
    ] {
        stand_pin(Some(wide_banded_video_pin((100, 80, 420, 320), 30.0)));
        take_pin_command();

        let (x, y) = a_caption_button_point(kind);
        assert!(
            unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on {kind:?} is the caption's to act on"
        );
        assert_eq!(
            the_pressed_button(),
            Some(kind),
            "so the press armed it, and took the capture with it"
        );

        let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
        assert!(
            unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
            "and the pointer is still on it, so the release is the caption's own to answer"
        );
        assert_eq!(
            take_pin_command(),
            Some(command),
            "which asks for the command that button exists to ask for"
        );
    }

    restore(previous_pin, previous_pid, previous_media);
}

/// Drop guard standing the standing pin's document mode (`the_pinned_document_is_full`) and
/// `CURRENT_MEDIA` (a 1x1 still of `kind`) for a caption test; restores both on drop, including on
/// panic, so no mode or media leaks into the next test.
struct DocumentCaptionPutBack {
    media: Option<MediaData>,
    full: bool,
}

impl DocumentCaptionPutBack {
    fn stood_at(kind: MediaType, full: bool) -> Self {
        let full_was = the_pinned_document_is_full();
        set_the_pins_document_full(full);
        let media_was = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let media = static_image_media(Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)), kind);
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = Some(media);
        }
        Self {
            media: media_was,
            full: full_was,
        }
    }
}

impl Drop for DocumentCaptionPutBack {
    fn drop(&mut self) {
        set_the_pins_document_full(self.full);
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = self.media.take();
        }
    }
}

/// CONTRACT: document pins offer the Full Mode caption button (`full_mode_button_offered` ->
/// `a_document_kind`); pressing and releasing asks `switch_document_mode`, i.e.
/// `ask_for_a_repin(path, !the_pinned_document_is_full())`, without touching `config.pdf_full_mode`
/// (same ask as the menu's `FullMode` row; the pin ends and is re-promoted through a synthetic hover).
/// Both directions: full-mode `Pdf` kind asks `false` (page); normal-mode `Office` kind asks `true`.
#[test]
fn the_full_mode_caption_button_toggles_the_document_mode() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let _media = DocumentCaptionPutBack::stood_at(MediaType::Pdf, true);
    let _ = crate::app::seam::take_the_repin_ask();

    let mut pin = wide_banded_video_pin((100, 80, 420, 320), 30.0);
    pin.path = PathBuf::from("report.docx");
    stand_pin(Some(pin));

    let caption = pinned_caption_geometry().expect("a pin with a caption above it");
    assert!(
        caption.full_mode_offered,
        "a document pin offers the Full Mode button"
    );
    assert!(
        pin_chrome::button_boxes(
            caption.width,
            caption.height,
            caption.dpi,
            true,
            caption.full_mode_offered,
        )
        .iter()
        .any(|button| button.kind == pin_chrome::CaptionButton::FullMode),
        "and the box list the press is read against carries it"
    );

    let press_and_release = |kind: pin_chrome::CaptionButton| {
        let (x, y) = a_caption_button_point(kind);
        assert!(
            unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on {kind:?} is the caption's to act on"
        );
        assert_eq!(the_pressed_button(), Some(kind), "so the press armed it");
        let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
        assert!(
            unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
            "and the release is the caption's own to answer"
        );
        assert_eq!(the_pressed_button(), None, "and it was let go of");
    };

    press_and_release(pin_chrome::CaptionButton::FullMode);
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((PathBuf::from("report.docx"), false)),
        "a Full Mode document asks to be taken up again as the single page"
    );

    // Flip to normal-mode page: document mode false, media kind Office (not the viewer's Pdf).
    set_the_pins_document_full(false);
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(static_image_media(
            Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)),
            MediaType::Office,
        ));
    }
    press_and_release(pin_chrome::CaptionButton::FullMode);
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((PathBuf::from("report.docx"), true)),
        "and a normal-mode page asks to be taken up again whole"
    );

    stand_pin(previous_pin);
}

/// CONTRACT: in a detached window the Full Mode caption button still hovers, arms and asks
/// `switch_document_mode` -> process-local `ask_for_a_repin(path, false)`; `config.pdf_full_mode`
/// is left standing.
#[test]
fn the_full_mode_caption_button_still_answers_in_a_detached_window() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let _media = DocumentCaptionPutBack::stood_at(MediaType::Pdf, true);
    let _ = crate::app::seam::take_the_repin_ask();

    crate::app::detach::this_window_is_its_own();
    struct DetachedForTheTest;
    impl Drop for DetachedForTheTest {
        fn drop(&mut self) {
            crate::app::detach::forget_this_window_is_its_own();
        }
    }
    let _detached = DetachedForTheTest;

    let mut pin = wide_banded_video_pin((100, 80, 420, 320), 30.0);
    pin.path = PathBuf::from("report.docx");
    stand_pin(Some(pin));

    let caption = pinned_caption_geometry().expect("a detached pin with a caption above it");
    assert!(
        caption.full_mode_offered,
        "a detached document pin still offers the Full Mode button"
    );
    assert!(
        pin_chrome::button_boxes(
            caption.width,
            caption.height,
            caption.dpi,
            true,
            caption.full_mode_offered,
        )
        .iter()
        .any(|button| button.kind == pin_chrome::CaptionButton::FullMode),
        "and its box list carries it"
    );

    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::FullMode);
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, y) };
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.hovered)),
        Some(pin_chrome::CaptionButton::FullMode),
        "the pointer is said to be on the mode button of a window of its own"
    );
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on Full Mode is the caption's to act on"
    );
    assert_eq!(
        the_pressed_button(),
        Some(pin_chrome::CaptionButton::FullMode),
        "so the press armed it"
    );
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and the release is the caption's own to answer"
    );
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((PathBuf::from("report.docx"), false)),
        "a detached Full Mode document asks its own process to take the file up again as the page"
    );
    assert!(
        CONFIG
            .lock()
            .map(|config| config.pdf_full_mode)
            .unwrap_or(false),
        "the setting is left standing"
    );

    stand_pin(previous_pin);
}

/// CONTRACT: `full_mode_button_offered` is false for a non-document kind (`MediaType::Video`), so
/// `pin_chrome::button_boxes` carries no `CaptionButton::FullMode`; the same answer feeds paint,
/// hit-testing and `publish_pin_button_boxes`.
#[test]
fn a_picture_pin_offers_no_full_mode_caption_button() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(wide_banded_video_pin((100, 80, 420, 320), 30.0)));
    let caption = pinned_caption_geometry().expect("a pin with a caption above it");
    assert!(
        !caption.full_mode_offered,
        "a film pin has no document mode to toggle"
    );
    let boxes = pin_chrome::button_boxes(
        caption.width,
        caption.height,
        caption.dpi,
        true,
        caption.full_mode_offered,
    );
    assert_eq!(boxes.len(), 9);
    assert!(boxes
        .iter()
        .all(|button| button.kind != pin_chrome::CaptionButton::FullMode));

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `pin_button_covers` (published boxes, `publish_pin_button_boxes`) reports the screen
/// point of the Minimize button as pin chrome, so the hook's `press_is_the_pins_chrome`
/// (`src/shell/explorer_hook/window_state.rs`) classifies the press as the pin's and not a pick of
/// the file under it; a point below the caption strip is not chrome, and the same press/release
/// still asks `PinCommand::Minimize` through the caption arm.
#[test]
fn the_caption_minimize_is_the_pins_chrome_and_not_a_file_under_it() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(wide_banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Minimize);
    let (left, top, caption) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let window = pin.window_box();
            Some((window.0, window.1, pin.caption))
        })
        .expect("a pin is up");

    // Publish the button boxes for the hook as the tick does
    // (`src/ui/preview_window.rs::publish_pin_button_boxes`); pin_button_covers reads those boxes.
    publish_pin_button_boxes();

    assert!(
        pin_button_covers((left + x, top + y)),
        "the Minimize button is the pin's own chrome"
    );
    assert!(
        !pin_button_covers((left + x, top + caption + y.max(1))),
        "while the media below the caption is the listing's, not the chrome's"
    );

    take_pin_command();
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on Minimize is the caption's to act on"
    );
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and the release is the caption's own to answer"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Minimize),
        "so the same press still minimizes the pin"
    );

    stand_pin(previous_pin);
}

/// CONTRACT: the `AlwaysOnTop` caption button arms on press; its release calls
/// `toggle_pin_always_on_top_from_the_pin`, which only queues `TrayMessage::TogglePinAlwaysOnTop`.
/// The tray side owns the setting flip, drained here by `answer_what_the_preview_side_asked`.
#[test]
fn the_always_on_top_caption_button_toggles_pin_always_on_top() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(wide_banded_video_pin((100, 80, 420, 320), 30.0)));
    take_pin_command();

    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::AlwaysOnTop);
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on AlwaysOnTop is the caption's to act on"
    );
    assert_eq!(
        the_pressed_button(),
        Some(pin_chrome::CaptionButton::AlwaysOnTop),
        "so the press armed it, and took the capture with it"
    );

    let before = pin_always_on_top();
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "so the release is the caption's own to answer"
    );
    // Release only queues the flip: `toggle_pin_always_on_top_from_the_pin` sends
    // `crate::app::seam::TrayMessage::TogglePinAlwaysOnTop`; the tray side owns the setting write and
    // `answer_what_the_preview_side_asked` (`src/shell/explorer_hook/main_loop.rs`) answers it here.
    crate::shell::explorer_hook::answer_what_the_preview_side_asked();
    assert_eq!(pin_always_on_top(), !before, "AlwaysOnTop was toggled");
    assert_eq!(the_pressed_button(), None, "and the button was let go of");

    // Toggle back so the global setting is restored.
    assert!(unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) });
    assert!(unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) });
    crate::shell::explorer_hook::answer_what_the_preview_side_asked();
    assert_eq!(pin_always_on_top(), before, "restored to original state");

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: a maximized pin (`pin.restore == Some(previous)`) draws the restore glyph under the
/// same `CaptionButton::Maximize` kind; press arms it, release asks `PinCommand::Maximize`, and
/// `toggle_pin_maximized` reads `pin.restore` to put the remembered box back.
#[test]
fn a_restore_down_button_asks_its_command_too() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    // Maximized state: pin.restore holds the pre-maximize box; the caption kind stays Maximize.
    let mut pin = wide_banded_video_pin((100, 80, 420, 320), 30.0);
    pin.restore = Some((100, 80, 420, 320));
    stand_pin(Some(pin));
    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Maximize);
    take_pin_command();

    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a restore-down is a caption button like any other"
    );
    assert_eq!(
        the_pressed_button(),
        Some(pin_chrome::CaptionButton::Maximize),
        "and the press armed it"
    );

    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "so the release is the caption's own to answer"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Maximize),
        "and it asks for the same command the maximize does — the loop is what reads the \
         remembered box and puts it back (see `toggle_pin_maximized`)"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: pressing `TransportPart::Volume` on the bar arms `transport.pressed`; releasing on
/// it calls `toggle_pin_volume(hwnd)`, so the popup opens and a second press/release closes it.
/// ORDER: `pinned_release` asks the volume/FPS knob arms before the transport arm; both must
/// decline without touching capture, which belongs to the bar's press.
#[test]
fn the_volume_button_opens_and_closes_its_popup() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = a_transport_part_point(pin_chrome::TransportPart::Volume);
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));

    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the level is the bar's to act on"
    );
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and the release is the bar's to answer"
    );
    assert!(
        pin_volume_open(),
        "so the popup is open, which is what a click on the button does"
    );

    // Second click: same press/release pair with `volume.open` now true, so the popup closes.
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a second hand on the level is the same button"
    );
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and the same release"
    );
    assert!(!pin_volume_open(), "so the popup is put away again");

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: for `OpenWith` and `OpenWithList` the press arms `pin.pressed`, and a release below
/// the caption reaches the caption arm, which takes the button off the pin (`pin.pressed == None`)
/// and returns true. The release is off the button (`still_on_it == false`), so the Shell call
/// (`open_path_with_default_app` / `show_open_with_dialog`) never runs: a test must not start a
/// program. If an earlier arm had dropped `pin.pressed`, the button would stay armed.
#[test]
fn the_two_hand_offs_reach_their_arm_on_a_press_and_a_release() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(wide_banded_video_pin((100, 80, 420, 320), 30.0)));

    for kind in [
        pin_chrome::CaptionButton::OpenWith,
        pin_chrome::CaptionButton::OpenWithList,
    ] {
        let (x, y) = a_caption_button_point(kind);
        assert!(
            unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on {kind:?} is the caption's to act on"
        );
        assert_eq!(the_pressed_button(), Some(kind), "so the press armed it");

        // Release at y == pin.caption (outside the caption strip): the caption arm takes
        // `pin.pressed` but `still_on_it == false`, so the Shell hand-off is declined and the
        // button coming off is the proof the arm ran.
        let (away_x, away_y) = (0, caption_height_of_the_pin());
        let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
        assert!(
            unsafe { pinned_release(HWND(0x1000 as *mut _), away_x, away_y, &window) },
            "so the release is the caption's own to answer"
        );
        assert_eq!(
            the_pressed_button(),
            None,
            "and the button came off the pin rather than being left for a release nothing owned"
        );
    }

    restore(previous_pin, previous_pid, previous_media);
}

/// Caption strip height (client px) of the standing pin, or 0. A release at y == this height is
/// outside the caption: `pinned_release`'s caption arm requires `y < caption_height` for
/// `still_on_it`, so this says "not on the button" without leaving the window.
fn caption_height_of_the_pin() -> i32 {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.caption))
        .unwrap_or(0)
}

/// CONTRACT: a seek press on `TransportPart::Seek` with `PinTransport::duration == None` returns
/// false from `pinned_transport_press` (`seek_press_arms` false) before `SetCapture`, leaving
/// `armed()` all false: no button, aim, drag or knob.
#[test]
fn a_seek_press_with_no_second_to_seek_to_claims_nothing() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let mut pin = banded_video_pin((100, 80, 420, 320), 30.0);
    pin.transport.duration = None;
    stand_pin(Some(pin));

    let (x, y) = seek_track_point();
    assert!(
        !unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
        "a press with no second to seek to is not the bar's to act on"
    );
    assert_eq!(
        armed(),
        (false, None, false, false),
        "nothing is claimed: no button, no aim, no drag, no knob"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: with a duration, `pinned_transport_press` on the seek track returns true, sets
/// `transport.seeking` to the clamped second (`pin_seconds_at`), and takes capture (`SetCapture`).
#[test]
fn a_seek_press_with_a_second_still_arms_the_scrub() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = seek_track_point();
    assert!(
        unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
        "a bar with a length to seek on is taken hold of"
    );
    let (_, aim, _, _) = armed();
    assert!(
        aim.is_some(),
        "and the scrub has its aim, which is what the release takes the file to"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `pinned_transport_release` with nothing armed (`transport.pressed`,
/// `transport.seeking`, `fps.seeking` all `None`) returns false without calling `release_capture`.
/// ORDER: `pinned_release` asks this arm after the volume/FPS knobs and before the audio-card and
/// caption arms, so a caption-button press reaches it with `pin.pressed` set; releasing capture
/// here would re-enter `pin_capture_lost` and drop that press before the caption arm reads it.
#[test]
fn a_transport_release_with_nothing_armed_leaves_the_pointer_alone() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = seek_track_point();
    let window = RecordedPinWindow::new(0x1000);
    assert!(
        !unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) },
        "nothing armed is nothing to answer"
    );
    assert_eq!(
        window.calls(),
        Vec::new(),
        "and the pointer is not touched: a release raised by an arm with nothing to say \
         re-enters `pin_capture_lost` before the caption's arm has read what the press armed, \
         and that road drops the pressed button out from under it"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `pinned_audio_control_release` with `audio_pressed == None` returns false without
/// calling `release_capture`. `pinned_release` asks it before the caption arm, so a caption press
/// reaches it and must be left untouched (a rebuilt pin can empty `audio_pressed` under the press).
#[test]
fn a_card_release_with_no_button_held_leaves_the_pointer_alone() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = seek_track_point();
    let window = RecordedPinWindow::new(0x1000);
    assert!(
        !unsafe { pinned_audio_control_release(HWND(0x1000 as *mut _), x, y) },
        "no button of the card was held"
    );
    assert_eq!(
        window.calls(),
        Vec::new(),
        "so this arm declines in silence, leaving the capture to whichever arm did take it"
    );

    stand_pin(previous_pin);
    restore_media(previous_media);
}

/// CONTRACT: `pinned_release` with no arm owning the press returns false and calls
/// `window.release_capture` exactly once — `finish_pin_drag`'s no-drag path, the last arm asked,
/// releases a capture it has no drag record for. Earlier arms must decline silently: each extra
/// release would be another `pin_capture_lost` re-entry for one press.
/// On Win32 `release_pin_capture` then guards the last resort by `GetCapture() == hwnd`.
#[test]
fn a_release_with_nothing_armed_anywhere_gives_the_pointer_back() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let (x, y) = seek_track_point();
    let window = RecordedPinWindow::new(0x1000);
    assert!(
        !unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "nothing anywhere is armed"
    );
    // One release, from finish_pin_drag's no-drag path (the last arm asked) and no other window
    // work: a refused release ends here.
    let calls = window.calls();
    assert_eq!(
        calls,
        vec![PinWindowCall::ReleaseCapture],
        "the road lets the pointer go once and does nothing else (got {calls:?})"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `pinned_volume_release` with `volume.dragging == false` returns false without calling
/// `release_capture` (it also clears `dragging`/`held`, so a swap or capture loss that dropped the
/// knob cannot steal another arm's capture). ORDER: asked after the menu hand-off and playlist
/// releases and before the FPS, transport, audio-card and caption arms.
#[test]
fn a_volume_release_with_no_knob_held_leaves_the_pointer_alone() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let window = RecordedPinWindow::new(0x1000);
    assert!(
        !unsafe { pinned_volume_release(HWND(0x1000 as *mut _), &window) },
        "no knob was held, so there is no knob to let go of"
    );
    assert_eq!(
        window.calls(),
        Vec::new(),
        "and this arm says nothing about the pointer: it is asked of every release on a pinned \
         window, so a release here means the pointer belongs to an arm further down"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `finish_pin_drag` with `pin.dragging == None` (a rebuilt pin drops the drag record
/// without releasing) still calls `window.release_capture` once and returns false. Shared end of
/// title-bar (`PinDragAction::Move`) and edge (`PinDragAction::Resize`) drags.
#[test]
fn a_drag_end_with_no_drag_gives_the_pointer_back() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(banded_video_pin((100, 80, 420, 320), 30.0)));

    let window = RecordedPinWindow::new(0x1000);
    assert!(
        !finish_pin_drag(HWND(0x1000 as *mut _), &window),
        "no drag is no drag to end"
    );
    assert_eq!(
        window.calls(),
        vec![PinWindowCall::ReleaseCapture],
        "so the pointer is let go of here too: one rule, every arm"
    );

    restore(previous_pin, previous_pid, previous_media);
}
/// CONTRACT: `reconcile_swap_take_up` reaps the in-flight relaunch (`reap_superseded_relaunch`;
/// an unconfirmed kill is parked in `ORPHANED_VIDEO_KILLS` via `retire_orphaned_player`), clears
/// `PIN_BOX_REQUEST` (the outgoing file's resize-drag box), and leaves `current_pinned_generation`
/// unchanged (a reconcile is not a gesture). In this test the kill of pid 102 is confirmed:
/// `VIDEO_PID` drops to 0 and `orphaned_video_kills()` stays empty.
#[test]
fn a_swap_reconciles_the_gesture_it_is_taking_up_with() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    stand_pin(Some(playing_pin((100, 80, 420, 320), 30.0)));
    let generation = current_pinned_generation();
    fake_end_relaunch(102, 30.0, false);
    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = Some((100, 80, 420, 320));
    }

    reconcile_swap_take_up();

    assert!(
        pending_pinned_relaunch().is_none(),
        "the relaunch behind it is reaped rather than left for the next run's sweep"
    );
    assert!(
        PIN_BOX_REQUEST
            .lock()
            .ok()
            .and_then(|request| *request)
            .is_none(),
        "and the box request goes with the file that made it"
    );
    assert!(
        current_pinned_generation() == generation,
        "and no generation is bumped for a reconcile, which is not a gesture"
    );
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        0,
        "and that relaunch is the outgoing film's own, so its kill is confirmed: nothing of the          film the pin left is left standing"
    );
    assert!(
        orphaned_video_kills().is_empty(),
        "reaped rather than parked for the next run's sweep"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// ORDER: caption Next press/release asks `PinCommand::NextFile`; `step_pinned_file` queues the
/// walk (returns `None`, arms a `PinWait`) with no relayout yet; `refresh_pin_chrome` keeps the
/// caption strip up and the bar down under the pointer; `take_up_pinned_window` then installs the
/// arrived file (Video => `hides_chrome`, changed chrome mode starts `PinChrome::hidden()`) and
/// the same cursor asks the caption back on refresh.
#[test]
fn a_step_from_the_caption_leaves_the_chrome_up_until_the_file_it_asked_for_lands() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 800, 320);
    let mut pin = wide_banded_video_pin(content, 30.0);
    pin.hides_chrome = true;
    stand_pin(Some(pin));
    pin_film_host::note_hosted_player(0, None);
    take_pin_command();
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    // Click Next: the command is queued for the loop and the step is what the walk will run.
    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Next);
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on Next is the caption's to act on"
    );
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and its release asks the step"
    );
    assert_eq!(take_pin_command(), Some(PinCommand::NextFile));

    let mut wait: Option<PinWait> = None;
    assert!(
        step_pinned_file(1, &mut wait, None).is_none(),
        "the click is a walk asked, not a file yet"
    );
    assert!(wait.is_some(), "so the planner owes it an answer");
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    let box_ = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let cursor = Some((box_.0 + x, box_.1 + y));

    // Before the file lands: no relayout/cover yet; the outgoing pin is still up and no hosted
    // player is drawing (`note_hosted_player(0, None)`), so refresh_pin_chrome's pointer branch
    // keeps the caption strip under the hand and the bar down.
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, Instant::now(), cursor))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "and the step leaves the chrome up while the outgoing film is live, with the pointer still on the chevron it clicked"
    );

    // The file lands: this stand-in is banded (`hides_chrome: false`) while `take_up_pinned_window`
    // builds a `MediaType::Video` pin with `hides_chrome: true` (chrome over the film). Changed
    // chrome mode -> take-up starts `PinChrome::hidden()`; same-mode steps carry the strip instead
    // (see `a_step_leaves_the_chrome_that_the_pointer_is_resting_on_up` in
    // `src/ui/preview_window/tests/pin_film_host_window.rs`).
    let arrived = take_up_pinned_window(Path::new("ws-k-chrome-nav-next.mkv"), content);
    stand_pin(Some(arrived));

    let shown = pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, Instant::now(), cursor))
    });
    assert_eq!(
        shown,
        Some(true),
        "and the same pointer asks the caption back over the file that arrived"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "the caption is back, with the bar left to its own end of the pin"
    );

    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }
    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `step_pinned_file` alone raises no chrome suppression: with the pointer on the Next
/// chevron and no hosted player drawing, `refresh_pin_chrome` keeps the caption strip up and the
/// bar down over the outgoing film.
#[test]
fn a_step_ask_leaves_the_chrome_up_while_the_outgoing_film_is_live() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    let content = (100, 80, 800, 320);
    let mut pin = wide_banded_video_pin(content, 30.0);
    pin.hides_chrome = true;
    stand_pin(Some(pin));
    pin_film_host::note_hosted_player(0, None);
    take_pin_command();
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Next);
    assert!(unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) });
    let window = CapturingWindow::around(RecordedPinWindow::new(0x1000));
    assert!(unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) });
    assert_eq!(take_pin_command(), Some(PinCommand::NextFile));
    let mut wait = None;
    assert!(step_pinned_file(1, &mut wait, None).is_none());
    assert!(wait.is_some(), "the planner owes the step an answer");
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    let box_ = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");
    let cursor = Some((box_.0 + x, box_.1 + y));
    pin_state().and_then(|mut pinned| {
        let pin = pinned.pin_mut()?;
        Some(refresh_pin_chrome(pin, Instant::now(), cursor))
    });
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.chrome.caption, pin.chrome.bar))),
        Some((true, false)),
        "and the chrome stands over the live film, with the pointer still on the chevron it clicked"
    );

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: for a `MediaType::Video` pin, `relayout_pinned_media` on `PinRelayoutRoad::TakeUp`
/// or `PinRelayoutRoad::BoxChange` begins no player (`restart_count() == 0`, no
/// `last_restart_reason()`) and leaves `VIDEO_PID` unchanged: the film follows its host.
#[test]
fn a_box_change_begins_no_player() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();
    clear_restart_count();

    let content = (100, 80, 420, 320);
    stand_pin(Some(playing_pin(content, 30.0)));
    assert_eq!(
        VIDEO_PID.load(Ordering::SeqCst),
        101,
        "a player is behind the band"
    );

    for road in [PinRelayoutRoad::TakeUp, PinRelayoutRoad::BoxChange] {
        clear_restart_count();
        relayout_pinned_media(
            &PathBuf::from("ws-k-chrome-nav.mkv"),
            content,
            96,
            None,
            road,
        );

        assert_eq!(
            restart_count(),
            0,
            "{road:?} begins no player: the film follows its host"
        );
        assert_eq!(
            last_restart_reason(),
            None,
            "so no reason line is written for a box"
        );
        assert_eq!(
            VIDEO_PID.load(Ordering::SeqCst),
            101,
            "and the player is the one that was there"
        );
    }

    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `pin_maximize_decided` with `restore == None` returns a box fitted inside `room` and
/// sets `restore = Some(previous content)`; passing that `restore` back clears it and returns a
/// box of the remembered content size (fitted to current shape, centred in `room`).
#[test]
fn a_maximize_remembers_its_box_and_a_restore_gives_it_back() {
    let room = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let content = (100, 100, 500, 400);

    let (maximized, restore) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content,
        restore: None,
        shape: Some((400, 300)),
        room,
    });
    assert_eq!(
        restore,
        Some(content),
        "a maximize remembers the box it had"
    );
    assert!(
        maximized.2 - maximized.0 <= room.right - room.left
            && maximized.3 - maximized.1 <= room.bottom - room.top,
        "fitted inside the room, got {maximized:?}"
    );

    let (back, restore) = pin_maximize_decided(PinMaximize {
        frame: PinFrame::Shaped,
        content: maximized,
        restore,
        shape: Some((400, 300)),
        room,
    });
    assert_eq!(restore, None, "a restore gives the maximize up");
    assert_eq!(
        (back.2 - back.0, back.3 - back.1),
        (content.2 - content.0, content.3 - content.1),
        "and puts back the size the user had"
    );
}

/// CONTRACT: `player_ex_style_for` ORs `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT`
/// and sets `WS_EX_TOPMOST` iff `!pinned() || pin_holds_the_front()`, without `WS_EX_LAYERED`
/// (the player draws its own surface). WHY transparent: ffplay's `left double-click toggle full
/// screen` is compiled in with no option to unbind it (verified on ffplay 9.0.2), so a hand on the
/// alpha-zero band would reach the player and enter fullscreen. The monitor thread
/// (`src/ui/preview_window/ffplay_window.rs::the_monitor_wait`: 5/20/100 ms) and the tick
/// (`ensure_video_window_topmost`) re-assert the same list.
#[test]
fn the_player_window_is_mouse_transparent() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_front = PIN_FRONT_OWED.load(std::sync::atomic::Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    // Stand an Always On Top pin so `pin_holds_the_front()` is true and the player becomes topmost.
    stand_pin(Some(overlay_pin((100, 80, 420, 320), PinChrome::always())));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
        config.pin_update_move_to_top = true;
    }
    assert!(
        pin_holds_the_front(),
        "a pin that is Always On Top holds the band, and that is the band the film is asserted into"
    );

    let style = player_ex_style_for(0);

    assert_eq!(
        style & WS_EX_TRANSPARENT.0 as isize,
        WS_EX_TRANSPARENT.0 as isize,
        "clicks on the band fall through the player's own window rather than reaching its SDL \
         handler"
    );
    assert_eq!(
        style & WS_EX_NOACTIVATE.0 as isize,
        WS_EX_NOACTIVATE.0 as isize,
        "and it still cannot take the keyboard"
    );
    assert_eq!(
        style & WS_EX_TOPMOST.0 as isize,
        WS_EX_TOPMOST.0 as isize,
        "and it is still kept above Explorer"
    );
    assert_eq!(
        style & WS_EX_TOOLWINDOW.0 as isize,
        WS_EX_TOOLWINDOW.0 as isize,
        "and it is still out of the taskbar"
    );
    assert_eq!(
        style & WS_EX_LAYERED.0 as isize,
        0,
        "and it is not made layered: a layered window draws from UpdateLayeredWindow and this \
         one is SDL's own surface, so this is the bit that could stop a film rendering"
    );
    // CONTRACT: player_ex_style_for is idempotent and preserves existing style bits (e.g.
    // WS_EX_APPWINDOW 0x0004_0000); monitor thread and tick re-apply it every pass.
    assert_eq!(
        player_ex_style_for(style),
        style,
        "re-asserting changes nothing"
    );
    assert_eq!(
        player_ex_style_for(0x0004_0000isize) & 0x0004_0000isize,
        0x0004_0000isize,
        "and a style the player was created with is not dropped"
    );

    PIN_FRONT_OWED.store(previous_front, std::sync::atomic::Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: on the mpv route `relayout_pinned_media` begins no player (`restart_count() == 0`)
/// for either `PinRelayoutRoad::BoxChange` or `PinRelayoutRoad::TakeUp`: mpv rescales itself in
/// the window it already has. Also asserts the `MediaType::NativeVideo` branch resizes in place
/// (`video_player::resize`) with no restart.
#[test]
fn a_box_change_moves_mpv_and_begins_nothing_again() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();

    // Switch from stand_video_media's FFmpeg-player stands to mpv.
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    stand_ffplay_in(Some(false));

    // NativeVideo arm: `video_player::resize` resizes the engine session in place and begins
    // nothing; then restore MediaType::Video for the mpv part below.
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.media_type = MediaType::NativeVideo;
        }
    }
    clear_restart_count();
    relayout_pinned_media(
        &PathBuf::from("ws-k-chrome-nav.mkv"),
        (100, 80, 420, 320),
        96,
        None,
        PinRelayoutRoad::BoxChange,
    );
    assert_eq!(
        restart_count(),
        0,
        "the engine is resized where it stands and begins nothing"
    );
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(media) = media.as_mut() {
            media.media_type = MediaType::Video;
        }
    }

    let content = (100, 80, 420, 320);
    let previous_own = pin_is_its_own_window();
    stand_pin(Some(playing_pin(content, 30.0)));
    // A film pin stands in its own window (`pin_stands_in_its_own_window`), where its host lives;
    // resize/take-up only move that host's box (`src/ui/preview_window/pin_film_host.rs`).
    pin_stands_in_its_own_window(true);
    clear_restart_count();

    relayout_pinned_media(
        &PathBuf::from("ws-k-chrome-nav.mkv"),
        content,
        96,
        None,
        PinRelayoutRoad::BoxChange,
    );
    assert_eq!(
        restart_count(),
        0,
        "mpv rescales itself, so a resize is a move and begins nothing again"
    );

    // `TakeUp` road: same player, same zero restarts.
    relayout_pinned_media(
        &PathBuf::from("ws-k-chrome-nav.mkv"),
        content,
        96,
        None,
        PinRelayoutRoad::TakeUp,
    );
    assert_eq!(
        restart_count(),
        0,
        "a take-up moves the window that is already showing the film and begins nothing"
    );

    pin_stands_in_its_own_window(previous_own);
    restore(previous_pin, previous_pid, previous_media);
}

/// CONTRACT: `settle_pinned_mpv_ontop` sends `set_ontop(pid, pin_holds_the_front())` — the JSON
/// line with `"command":["set_property","ontop",<bool>]` and `"async":true` — when `VIDEO_PID`'s
/// image is `MPV_IMAGE_NAME`; FFmpeg's player is placed by this app and gets no IPC line.
/// WHY: a top-level mpv launches with `--ontop` (`video_launch::mpv_args`) and a pin adopting a
/// hover's player keeps that flag, which can disagree with the pin's `pin_always_on_top`; the
/// property is re-asked over IPC so a running film is corrected without a relaunch.
#[test]
fn a_pinned_mpv_film_is_told_the_pins_own_answer_about_the_topmost_band() {
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(101, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_video_media();
    let before = pin_always_on_top();

    // Stand mpv as the held player on VIDEO_PID 101 with a remembered pipe; clear the IPC log.
    stand_pin(Some(playing_pin((100, 80, 420, 320), 0.0)));
    note_player_process(101, MPV_IMAGE_NAME);
    mpv_ipc::remember_pipe(101, "a-pinned-ontop-pipe", false);
    mpv_ipc::clear_noted();

    let set_top = |top: bool| {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_always_on_top = top;
        }
    };

    set_top(false);
    settle_pinned_mpv_ontop();
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","ontop",false],"async":true}"#
        )],
        "a pin that is not Always On Top tells its film to leave the topmost band"
    );

    set_top(true);
    mpv_ipc::clear_noted();
    settle_pinned_mpv_ontop();
    assert_eq!(
        mpv_ipc::noted_lines(),
        vec![format!(
            "{}\n",
            r#"{"command":["set_property","ontop",true],"async":true}"#
        )],
        "and one that is tells it to hold the band the pin's chrome is raised over"
    );

    // Non-mpv route: image FFPLAY_IMAGE_NAME makes settle_pinned_mpv_ontop return early; no line.
    note_player_process(101, FFPLAY_IMAGE_NAME);
    mpv_ipc::clear_noted();
    settle_pinned_mpv_ontop();
    assert!(
        mpv_ipc::noted_lines().is_empty(),
        "FFmpeg's player is placed by this app and is told nothing about bands"
    );

    set_top(before);
    restore(previous_pin, previous_pid, previous_media);
    note_player_process(previous_pid, previous_image);
    mpv_ipc::forget_pipe(101);
    mpv_ipc::clear_noted();
}
