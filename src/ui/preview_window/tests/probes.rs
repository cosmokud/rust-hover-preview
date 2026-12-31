use super::*;

/// A published press reaches the pin's press handling; a tick publishing no press leaves state and count alone.
///
/// WHY a monotonic count, not a bit: the Explorer hook polls faster than the preview tick
/// (`src/ui/preview_window/pin_drag.rs::publish_pin_media_press`), so a press published as a bit
/// would be overwritten by the next tick's "no press" before this side looked, and a click that
/// began and ended between two ticks would be a drag that never began. The hook is the single
/// `GetAsyncKeyState` reader; reading the press bit here took listing clicks (`Pin Mode → Update Preview`)
/// away from it (`left_button_down`, `src/shell/explorer_hook/input.rs`).
#[test]
fn a_published_press_is_not_missed_by_a_slower_poll() {
    let _room = the_room_to_itself();

    // GOTCHA: `PIN_MEDIA_LEFT_DOWN`/`PIN_MEDIA_LEFT_PRESSES` are process-global; the room serializes
    // every test that publishes them (`src/ui/preview_window/tests/pin_gesture_no_restart.rs`), and
    // `POINTER_STAND_IN` (`src/ui/preview_window/tests.rs`) is held beside it as the other stand-in tests do.
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let before = pin_media_press_count();

    // A tick with no press changes neither the published level nor the count.
    publish_pin_media_press(false, false);
    assert!(!left_button_down(), "and the button is up");
    assert_eq!(
        pin_media_press_count(),
        before,
        "a tick with no press in it publishes no press"
    );

    // A press advances the count and publishes the button down while the hand is on it.
    publish_pin_media_press(true, true);
    let pressed = pin_media_press_count();
    assert!(pressed > before, "a press is a count that moved");
    assert!(left_button_down(), "and the button is down under the hand");

    // Release leaves the count where the press left it, so the next poll does not read the
    // still-down level as a second press.
    publish_pin_media_press(false, false);
    assert_eq!(pin_media_press_count(), pressed, "a release is not a press");

    // A second press advances the count again: a second click must begin a second drag.
    publish_pin_media_press(true, true);
    assert!(
        pin_media_press_count() > pressed,
        "each press moves the count again"
    );
}

/// Whole app path for one file without Explorer: starts the preview loop, shows the file as a hover does, prints what follows.
/// Ignored; driven by `RHP_APP_PROBE` (`$env:RHP_APP_PROBE = "<document>.svg"; cargo test -- --ignored --nocapture app_hover_probe`).
#[test]
#[ignore = "shows a preview window"]
fn app_hover_probe() {
    let _room = the_room_to_itself();

    let Ok(path) = std::env::var("RHP_APP_PROBE") else {
        println!("set RHP_APP_PROBE to a path");
        return;
    };
    let path = PathBuf::from(path);

    println!(
        "engine available: {}",
        crate::engines::webview_preview::is_available()
    );
    println!(
        "document: {}",
        crate::engines::webview_preview::draws(&path)
    );
    // XREF: `media_engine_plays` = `video_route(path) == VideoRoute::MediaEngine`
    // (`src/ui/preview_window/video_hw.rs::video_route`: chosen engine + fallback order, installed
    // players, and `named_for_the_media_engine` + can-decode only for a Native candidate);
    // `ffplay_available` reports the FFmpeg player install. Printed for every file, not only videos:
    // a probe reports the machine. Machine-only counterpart: `video_engine_probe`
    // (`src/ui/preview_window/tests/video_engine.rs`).
    println!(
        "video: the media engine plays it = {}, and ffplay is installed = {}",
        media_engine_plays(&path),
        crate::formats::codecs::ffplay_available()
    );

    std::thread::spawn(run_preview_window);
    std::thread::sleep(Duration::from_millis(500));

    show_preview(&path, 200, 200, None);

    for step in 0..25 {
        std::thread::sleep(Duration::from_millis(200));

        let media = CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().map(|media| {
                (
                    media.current_width(),
                    media.current_height(),
                    media.frames.len(),
                    media.media_type.is_native_video(),
                    // Whether any pixel left the uniform BGRA 40 placeholder a video preview opens
                    // with (`src/ui/preview_window/load.rs::load_video_thumbnail`) — the one visible
                    // difference between a video that plays and one that does not.
                    media
                        .current_pixels()
                        .as_chunks::<4>()
                        .0
                        .iter()
                        .any(|pixel| pixel[..3] != [40, 40, 40]),
                )
            })
        });

        println!(
            "{:>5} ms: engine_showing={} (w, h, frames, native video, framed)={:?}",
            (step + 1) * 200,
            crate::engines::webview_preview::is_showing(),
            media
        );

        if crate::engines::webview_preview::is_showing() {
            break;
        }
    }

    // Optional hold (`RHP_APP_PROBE_HOLD_MS`) for probes that measure what is on screen rather
    // than how long it took to get there.
    let hold = std::env::var("RHP_APP_PROBE_HOLD_MS")
        .ok()
        .and_then(|ms| ms.trim().parse().ok())
        .unwrap_or(0);
    if hold > 0 {
        std::thread::sleep(Duration::from_millis(hold));
    }

    hide_preview();
    std::thread::sleep(Duration::from_millis(300));
    println!(
        "after hide: engine_showing={}",
        crate::engines::webview_preview::is_showing()
    );
}

/// Move the real pointer to a screen point via `SendInput`, as a hand would.
///
/// WHY: a drag is a sequence of moves delivered to whatever window is under the pointer, so nothing
/// less than a real move is one.
/// GOTCHA: only two `#[ignore]`d probes call this — `pin_drawing_drag_probe` (through itself and
/// its `drag_places_per_second` helper) and `pin_text_caret_lag_probe` — and it teleports the
/// user's real pointer and leaves it where the probe finished. Plain tests step with
/// `step_the_pin_drag_by`, which reads the cursor without moving it.
pub(super) fn send_pointer_to(x: i32, y: i32) {
    use windows::Win32::UI::WindowsAndMessaging::{
        GetSystemMetrics, SM_CXVIRTUALSCREEN, SM_CYVIRTUALSCREEN, SM_XVIRTUALSCREEN,
        SM_YVIRTUALSCREEN,
    };

    unsafe {
        let (left, top) = (
            GetSystemMetrics(SM_XVIRTUALSCREEN),
            GetSystemMetrics(SM_YVIRTUALSCREEN),
        );
        let (wide, high) = (
            GetSystemMetrics(SM_CXVIRTUALSCREEN),
            GetSystemMetrics(SM_CYVIRTUALSCREEN),
        );
        let scaled =
            |value: i32, from: i32, over: i32| ((value - from).max(0) * 65535) / (over - 1).max(1);

        send_inputs(&[mouse_input(
            scaled(x, left, wide),
            scaled(y, top, high),
            MOUSEEVENTF_MOVE | MOUSEEVENTF_ABSOLUTE,
        )]);
    }
}

/// Window the pointer is held by, stand-in for the machine's own capture (`GetCapture`).
///
/// A test window is not a window on the desktop capture is asked about; under cfg(test)
/// `src/ui/preview_window/pin_drag.rs::the_window_holds_the_pointer` reads this slot through
/// `the_pointer_is_held`.
static POINTER_HELD_BY: AtomicIsize = AtomicIsize::new(0);

pub(super) fn the_pointer_is_held_by(hwnd: HWND) {
    POINTER_HELD_BY.store(hwnd.0 as isize, Ordering::SeqCst);
}

pub(super) fn let_the_pointer_go() {
    POINTER_HELD_BY.store(0, Ordering::SeqCst);
}

pub(in crate::ui::preview_window) fn the_pointer_is_held() -> isize {
    POINTER_HELD_BY.load(Ordering::SeqCst)
}

/// Stand-in for the machine's live left-button reading (`GetKeyState`): `-1` = answer with the published level, `0`/`1` = explicit up/down.
///
/// A test has no hand, so the unanswered reading would depend on whether the user happens to be
/// clicking. `src/ui/preview_window/pin_drag.rs::the_left_button_is_down_now` reads this slot
/// under cfg(test) via `the_button_is_pressed_now`; a test of the two readings disagreeing sets
/// its own answer with `the_button_is_down_now`.
static BUTTON_DOWN_NOW: std::sync::atomic::AtomicI8 = std::sync::atomic::AtomicI8::new(-1);

pub(super) fn the_button_is_down_now(down: bool) {
    BUTTON_DOWN_NOW.store(down as i8, Ordering::SeqCst);
}

pub(super) fn let_the_button_answer_for_itself() {
    BUTTON_DOWN_NOW.store(-1, Ordering::SeqCst);
}

pub(in crate::ui::preview_window) fn the_button_is_pressed_now(published: bool) -> bool {
    match BUTTON_DOWN_NOW.load(Ordering::SeqCst) {
        -1 => published,
        down => down != 0,
    }
}

/// Step a drag in progress by `(dx, dy)` without moving the pointer: a step is `cursor - drag.from`, and `apply_pin_drag` reads the live cursor itself (`src/ui/preview_window/pin_geometry.rs::apply_pin_drag` -> `PinWindow::pointer` -> `GetCursorPos`).
///
/// The anchor is put `(dx, dy)` behind the real cursor; callers' `apply_pin_drag` measures the step
/// from there and the user's pointer stays where it was, which is what a plain `cargo test` owes
/// the desktop (see `src/ui/preview_window/tests/pin_edges.rs::a_border_stroke`).
pub(super) fn step_the_pin_drag_by(dx: i32, dy: i32) {
    let at = cursor_screen_point().expect("the pointer is somewhere on the desktop");
    let mut anchored = false;
    with_pin(|pin| {
        if let Some(drag) = pin.dragging.as_mut() {
            drag.from = (at.0 - dx, at.1 - dy);
            // GOTCHA: `drag.carried` holds the last measured cursor point; an unmoved cursor would
            // early-return in `apply_pin_drag` and drop the step, so reset it to the sentinel.
            drag.carried = (i32::MIN, i32::MIN);
            anchored = true;
        }
    });
    assert!(anchored, "a step is asked for with a drag going");
}

fn send_left_button(down: bool) {
    send_inputs(&[mouse_input(
        0,
        0,
        if down {
            MOUSEEVENTF_LEFTDOWN
        } else {
            MOUSEEVENTF_LEFTUP
        },
    )]);
}

/// Press and release the pin key (VK 0x20) via `SendInput`; the low-level keyboard hook
/// (`src/shell/key_input.rs`) counts real key-downs, so this is the only way to give it one without a hand.
fn send_pin_key() {
    use windows::Win32::UI::Input::KeyboardAndMouse::{KEYBDINPUT, KEYBD_EVENT_FLAGS, VIRTUAL_KEY};

    fn key(vk: VIRTUAL_KEY, flags: KEYBD_EVENT_FLAGS) -> INPUT {
        INPUT {
            r#type: INPUT_TYPE(1),
            Anonymous: INPUT_0 {
                ki: KEYBDINPUT {
                    wVk: vk,
                    wScan: 0,
                    dwFlags: flags,
                    time: 0,
                    dwExtraInfo: 0,
                },
            },
        }
    }

    send_inputs(&[
        key(VIRTUAL_KEY(0x20), KEYBD_EVENT_FLAGS(0)),
        key(VIRTUAL_KEY(0x20), KEYBD_EVENT_FLAGS(0x0002)),
    ]);
}

fn mouse_input(dx: i32, dy: i32, flags: MOUSE_EVENT_FLAGS) -> INPUT {
    INPUT {
        r#type: INPUT_TYPE(0),
        Anonymous: INPUT_0 {
            mi: MOUSEINPUT {
                dx,
                dy,
                mouseData: 0,
                dwFlags: flags,
                time: 0,
                dwExtraInfo: 0,
            },
        },
    }
}

fn send_inputs(inputs: &[INPUT]) {
    unsafe {
        let sent = SendInput(inputs, std::mem::size_of::<INPUT>() as i32);
        assert_eq!(
            sent as usize,
            inputs.len(),
            "SendInput refused {sent} of {} — another program is holding the input desktop",
            inputs.len()
        );
    }
}

/// Document the drag probe drags: `RHP_APP_PROBE`, else `<temp>/rhp-pin-drag-probe.svg`; a plain SVG is written to the path when it does not exist, so the probe runs with nothing set up.
fn probe_document() -> PathBuf {
    let path = match std::env::var("RHP_APP_PROBE") {
        Ok(path) => PathBuf::from(path),
        Err(_) => std::env::temp_dir().join("rhp-pin-drag-probe.svg"),
    };
    if !path.exists() {
        std::fs::write(
            &path,
            b"<svg xmlns='http://www.w3.org/2000/svg' width='200' height='200'>\
                  <rect width='200' height='200' fill='#2b6'/><circle cx='100' cy='100' r='60' fill='#fff'/>\
                  </svg>",
        )
        .expect("a written document");
    }
    path
}

/// Hover a document, pin it with the pin key, and return the drawing's box; asserts the engine window is at its centre.
/// The box is where a hand carrying the window presses: `pinned_engine_press_action` resizes on frame edges and moves on the media interior.
fn pin_a_document(path: &std::path::Path) -> ScreenRegion {
    std::thread::spawn(run_preview_window);
    std::thread::sleep(Duration::from_millis(500));

    show_preview(path, 200, 200, None);

    let mut landed = false;
    for _ in 0..100 {
        std::thread::sleep(Duration::from_millis(100));
        if crate::engines::webview_preview::showing_path().as_deref() == Some(path) {
            landed = true;
            break;
        }
    }
    assert!(landed, "the document never reached the browser");

    crate::shell::key_input::spawn_key_watcher();
    crate::shell::key_input::refresh();
    std::thread::sleep(Duration::from_millis(200));
    send_pin_key();

    let mut up = false;
    for _ in 0..50 {
        std::thread::sleep(Duration::from_millis(100));
        if pinned() {
            up = true;
            break;
        }
    }
    assert!(up, "the pin never came up");

    let Some(content) = pinned_content() else {
        panic!("a pinned window with no media box");
    };
    assert!(
        engine_window_is_at((content.0 + content.2) / 2, (content.1 + content.3) / 2),
        "the engine's own window is not where the drawing is",
    );

    content
}

/// End-to-end pinned-drawing fault probe (ignored, needs a desktop): pins a document the engine draws, drags over the drawing at hand rate, then presses the caption's close button.
///
/// Questions checked, in order:
///
/// 1. The drag moves the pin window — a drag of the drawing is supposed to move it; a fix that simply refused the drag would discard the feature.
/// 2. Rate: the drawing's press is taken by the engine's browser window, so the pin's own window gets no `WM_MOUSEMOVE`. The drag is hook-carried (`src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand`) and must follow the pointer at pointer rate (`drag_places_per_second`), not at the tick's `STATIC_PIN_WAIT_MS` pace.
/// 3. The window still answers afterwards: a caption close click closes it. Both 2 and 3 are the same fault (a press over the drawing taken by somebody else's window) read two ways; one probe covers both because the engine is a per-process singleton (`ENGINE` in `src/engines/webview_preview/api.rs`), so a second probe could not stand up its own document.
///
/// The press is published, not waited for: the Explorer hook counts presses and publishes the button level (`publish_pin_media_press`), and the loop answers that publication because the engine window is another process's and never delivers the pin a message. A probe with no Explorer publishes what the hook would; everything downstream is production code.
///
/// Ignored; driven by `RHP_APP_PROBE` (`$env:RHP_APP_PROBE = "<document>.svg"; cargo test -- --ignored --nocapture pin_drawing_drag_probe`).
#[test]
#[ignore = "drives the pointer over a pinned drawing"]
fn pin_drawing_drag_probe() {
    let _room = the_room_to_itself();

    let path = probe_document();
    let content = pin_a_document(&path);
    println!("drawing at {content:?}");

    let before = pinned_window_box().map(|(window, ..)| window);
    let latched = |()| pin_state().and_then(|state| state.pin().map(|pin| pin.dragging.is_some()));

    // The drag: press on the drawing, carry across it step by step, release.
    let (cx, cy) = ((content.0 + content.2) / 2, (content.1 + content.3) / 2);
    send_pointer_to(cx, cy);
    std::thread::sleep(Duration::from_millis(120));
    send_left_button(true);
    publish_pin_media_press(true, true);
    std::thread::sleep(Duration::from_millis(120));
    for step in 1..=24 {
        send_pointer_to(cx - step * 8, cy - step * 4);
        publish_pin_media_press(true, false);
        std::thread::sleep(Duration::from_millis(25));
    }
    send_left_button(false);
    publish_pin_media_press(false, false);
    std::thread::sleep(Duration::from_millis(400));

    let after = pinned_window_box().map(|(window, ..)| window);
    println!(
        "after the drag: pinned={}, window {before:?} -> {after:?}, drag still latched={:?}",
        pinned(),
        latched(()),
    );

    // A drag of the drawing must move the window (the feature); assert it before anything else —
    // a window that followed the hand was listening.
    assert!(
        before != after,
        "a drag of the drawing did not move the window"
    );

    // And afterwards: is it still a window?
    assert!(
        pinned(),
        "the pin did not survive a drag of its own drawing — it was taken down rather than left"
    );

    // Fault guarded: a hand-carried drag paced by the tick (`STATIC_PIN_WAIT_MS` = 50 ms for a
    // pinned static page, ~20 places/s) is the window thrown after the pointer;
    // `carry_pin_drag_with_the_hand` must keep it at pointer rate. Asked of the drawing's current
    // place, since the drag above moved it.
    let Some(content) = pinned_content() else {
        panic!("a pinned window with no media box");
    };
    let rate = drag_places_per_second(((content.0 + content.2) / 2, (content.1 + content.3) / 2));
    // Pointer is stepped 3,2 px every 4 ms (250 places/s, faster than any display refresh): a
    // carry loop that keeps up lands near pointer rate; a tick-paced carry (~20/s) falls below the bar.
    assert!(
        rate >= 100.0,
        "a pinned drawing followed the pointer at only {rate:.0} places a second"
    );

    let close = close_button_on_screen();
    send_pointer_to(close.0, close.1);
    std::thread::sleep(Duration::from_millis(120));
    // Say so explicitly: a missing close button would otherwise surface only as the confusing
    // failure of the close click itself.
    assert_eq!(
        cursor_screen_point(),
        Some(close),
        "the close button is not where the window was asked to put it",
    );
    send_left_button(true);
    std::thread::sleep(Duration::from_millis(120));
    send_left_button(false);

    let mut closed = false;
    for _ in 0..30 {
        std::thread::sleep(Duration::from_millis(100));
        if !pinned() {
            closed = true;
            break;
        }
    }
    assert!(
        closed,
        "a drag of the drawing left a window whose caption answers nothing"
    );

    hide_preview();
}

/// Distinct places per second the pinned window was put at while carried from `from`.
///
/// A delivered Move drag applies each `WM_MOUSEMOVE` (`pin_input::pinned_mouse_move` -> `apply_pin_drag`; resize moves are capped to one per tick in `event_loop`) and wakes `wait_preview_channel` at once, so it follows the pointer at pointer rate. A drawing's press is taken by the engine's browser window, so its drag is hook-carried: `src/ui/preview_window/pin_drag.rs::carry_pin_drag_with_the_hand` spins while the hand moves and applies the live pointer. Regression guarded: a tick-paced carry (`STATIC_PIN_WAIT_MS` = 50 ms -> ~20 places/s) throws the window after the pointer instead.
///
/// Counted from a sampler thread (500 us) reading `window_origin`, so the window is measured rather
/// than the loop; the pointer is stepped every 4 ms so a loop that keeps up sees each step.
fn drag_places_per_second(from: (i32, i32)) -> f64 {
    const STEPS: i32 = 120;
    const STEP_EVERY: Duration = Duration::from_millis(4);

    let (cx, cy) = from;
    send_pointer_to(cx, cy);
    std::thread::sleep(Duration::from_millis(120));
    send_left_button(true);
    publish_pin_media_press(true, true);
    std::thread::sleep(Duration::from_millis(120));

    let watching = std::sync::Arc::new(AtomicBool::new(true));
    let places = std::sync::Arc::new(Mutex::new(0usize));
    let watcher = {
        let watching = watching.clone();
        let places = places.clone();
        let hwnd = PREVIEW_HWND.load(Ordering::SeqCst);
        std::thread::spawn(move || {
            let hwnd = HWND(hwnd as *mut _);
            let mut last = None;
            while watching.load(Ordering::Acquire) {
                if let Some((left, top, ..)) = window_origin(hwnd) {
                    if last != Some((left, top)) {
                        last = Some((left, top));
                        *places.lock().expect("the places seen") += 1;
                    }
                }
                std::thread::sleep(Duration::from_micros(500));
            }
        })
    };

    let began = Instant::now();
    for step in 1..=STEPS {
        // Move right and down, where the pin has room: walking a window off-screen stops it for
        // reasons unrelated to the pace being measured.
        send_pointer_to(cx + step * 3, cy + step * 2);
        publish_pin_media_press(true, false);
        std::thread::sleep(STEP_EVERY);
    }
    let took = began.elapsed();
    send_left_button(false);
    publish_pin_media_press(false, false);
    watching.store(false, Ordering::Release);
    watcher.join().expect("the watcher");

    let places = places.lock().expect("the places seen");
    let rate = *places as f64 / took.as_secs_f64();
    println!(
        "a {took:?} drag of {STEPS} steps put the window at {} places — {rate:.0}/s, with the \
             pointer itself moving at {:.0}/s",
        *places,
        STEPS as f64 / took.as_secs_f64(),
    );
    rate
}

/// Screen point of the caption's close button, found by asking the chrome that draws it (`pin_chrome::button_at` via `pinned_caption_geometry`) and placed against the live window box (`window_origin`), not the pin state: a click is delivered to a real window under the pointer and nothing else.
fn close_button_on_screen() -> (i32, i32) {
    let hwnd = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    let Some((left, top, width, _)) = window_origin(hwnd) else {
        panic!("no pinned window to find a button on");
    };
    let Some(caption) = pinned_caption_geometry() else {
        panic!("a pinned window with no caption");
    };
    let y = caption.height / 2;
    let closes: Vec<i32> = (0..width)
        .filter(|x| {
            pin_chrome::button_at(
                *x,
                y,
                caption.width,
                caption.height,
                caption.dpi,
                false,
                caption.full_mode_offered,
            ) == Some(pin_chrome::CaptionButton::Close)
        })
        .collect();
    let Some(span) = closes.first().zip(closes.last()) else {
        panic!("no close button on this caption")
    };

    // Middle of the button, not its first pixel: on a framed pin the frame edge is asked before
    // the caption (`pin_input::pinned_press_on`), so a press on the outermost column resizes
    // instead of clicking.
    (left + (span.0 + span.1) / 2, top + y)
}

/// A video replaced in place is re-probed rather than cropped and sized from the old file's answer: `VideoGeometryKey` carries `file_version`.
#[test]
fn keys_a_probed_geometry_by_the_files_version() {
    // Own fixture folder under `<temp>/rust-hover-preview-video-tests/geometry`: tests run in
    // parallel, and one clearing its fixtures must not remove another's.
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-video-tests")
        .join("geometry");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("keyed.mp4");
    std::fs::write(&path, b"one").expect("a written file");

    let key = |path: &PathBuf| VideoGeometryKey {
        path: path.clone(),
        version: file_version(path),
    };

    let first = key(&path);
    assert!(first == key(&path), "the same file is the same key");

    std::fs::write(&path, b"a longer file").expect("a rewritten file");
    assert!(first != key(&path), "a rewritten file is another key");

    let _ = std::fs::remove_file(&path);
}

/// 1920x1080 is not a letterbox, however cropdetect floors it: 8 rows off one axis is codec padding (below `VIDEO_CROP_MIN_AXIS_TRIM_PX` = 16), and a pin sized 1920x1072 would show a 4-px desktop band above and below on a 1080-row screen.
///
/// A real 1.85:1 letterbox inside the 10% cap is still accepted; a 2.40:1 picture (280 rows off) is refused by `VIDEO_CROP_MAX_AXIS_TRIM_RATIO` (0.10 of the axis, `src/ui/preview_window/video_probe.rs`), not here.
#[test]
fn refuses_a_crop_that_is_only_codec_padding() {
    assert!(
        !validate_detected_crop(
            VideoCrop {
                width: 1920,
                height: 1072,
                x: 0,
                y: 4,
            },
            1920,
            1080
        ),
        "eight rows of a 1080-row frame is padding, not a letterbox"
    );

    assert!(
        validate_detected_crop(
            VideoCrop {
                width: 1920,
                height: 1037,
                x: 0,
                y: 22,
            },
            1920,
            1080
        ),
        "a 1.85:1 picture in a 16:9 frame is a letterbox and is cropped to"
    );
}

/// Detector floors to 8, not 16: common frame heights (480/720/1080/1440/2160) are multiples of 8, so a whole frame reports zero trim and `validate_detected_crop` refuses it; round 16 floored 1080 to 1072 (`src/ui/preview_window/video_probe.rs::VIDEO_CROPDETECT_ROUND`).
#[test]
fn asks_the_detector_to_floor_to_eight() {
    assert_eq!(video_cropdetect_filter(), "cropdetect=24:8:0");
}

/// `audio_track_from_report` parses only the audio stream: fields are read while `in_audio`; `codec_name` arrives before `codec_type`, so the name is held (`held_codec`) and adopted or dropped at the type line. No `codec_type=audio` stream -> `None` (`src/ui/preview_window/audio_engine.rs::audio_track_from_report`).
#[test]
fn reads_a_sound_out_of_an_ffprobe_report() {
    let report = "codec_name=h264\ncodec_type=video\nwidth=1920\n\
                      codec_name=flac\ncodec_type=audio\nsample_rate=44100\nchannels=2\n\
                      bit_rate=1006000\nduration=562.31\n";

    let track = audio_track_from_report(report).expect("a sound in the report");
    assert_eq!(track.player, Player::Ffmpeg);
    assert_eq!(track.codec.as_deref(), Some("FLAC"));
    assert_eq!(track.rate, Some(44_100));
    assert_eq!(track.channels, Some(2));
    assert_eq!(track.bitrate, Some(1_006_000));
    assert_eq!(track.duration, Some(562.31));

    assert_eq!(
        audio_track_from_report("codec_name=h264\ncodec_type=video\nduration=10.0\n"),
        None,
        "a file with no sound stream in it is not a sound, however it is named"
    );
}

/// Prints what the audio probe and card pipeline report for the files in `RHP_AUDIO_PROBE` (semicolon-separated), with the painted card size.
///
/// Ignored; reads real files. For a track whose player is `Player::Native` it also starts the media engine audio session (`video_player::play_audio`), prints playing state/position/duration and stops it.
///
/// ```text
/// $env:RHP_AUDIO_PROBE = "<sound>.flac;<sound>.opus"
/// cargo test audio_probe -- --ignored --nocapture
/// ```
#[test]
#[ignore = "reads the files named in RHP_AUDIO_PROBE"]
fn audio_probe() {
    let Ok(list) = std::env::var("RHP_AUDIO_PROBE") else {
        println!("set RHP_AUDIO_PROBE to one or more paths, separated by ';'");
        return;
    };

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(PathBuf::from)
    {
        println!("\n--- {} ---", path.display());
        println!(
            "the lists call it a sound: {}, and the preview is shown: {}",
            named_as(&path, PreviewType::Audio),
            drawn_as_audio(&path)
        );

        let started = Instant::now();
        let probed = probe_audio_track(&path);
        println!("probe: {probed:?} ({} ms)", started.elapsed().as_millis());

        // A container with a video's name is what the verdict exists for: what the video probe
        // finds in it and what the router says once that probe has answered.
        let named_video = named_as(&path, PreviewType::Videos);
        if named_video {
            println!(
                "the video probe answered {}",
                match probe_video_geometry(&path) {
                    ProbedGeometry::Measured(_) => "a shape",
                    ProbedGeometry::Unmeasurable => "nothing to measure",
                }
            );
            println!(
                "and the router calls it {:?}",
                CONFIG
                    .lock()
                    .ok()
                    .and_then(|config| crate::formats::routing::kind_of(&path, &config))
            );
            println!("its card is drawn: {}", drawn_as_audio(&path));
        }

        let Some(track) = probed else {
            println!("nothing here plays this file");
            continue;
        };

        println!(
            "the card says: {:?}",
            audio_preview::facts_of(&track, &path)
        );
        for (elapsed, duration) in [
            (None, None),
            (Some(67.0), track.duration),
            (Some(0.5), None),
        ] {
            let Some(card) = audio_card(&path, elapsed, duration, 0, 0, None) else {
                continue;
            };
            let options = current_audio_options();
            let (width, height) =
                audio_preview::measure(&card, 4096, 2160, 96, options).expect("a measured card");
            let painted =
                audio_preview::render(&card, width, height, 96, options).expect("a painted card");

            println!(
                "card at {elapsed:?} / {duration:?}: {width}x{height}, {} bytes of frame",
                painted.0.len()
            );
        }

        // What the engine actually does with the file — the probe beside it does not answer this:
        // a probe says this machine has a decoder, a hover needs a player that gets somewhere. They
        // came apart once: a name the engine resolved as a URL was refused after `Play` had already
        // answered, so a file probed as playable drew a card whose clock never moved
        // (`src/readers/video_player/session.rs::Session::begin`). The position below tells them
        // apart: a failed session reports not playing and position stuck at 0; a playing one reports
        // both moving. Engine only: FFmpeg's player is a separate process and nothing here draws
        // from it.
        if track.player == Player::Native {
            let volume = current_audio_volume().max(1);
            let seek = current_audio_seek();
            let start = audio_seek::start_position(&path, seek, track.duration);
            println!("starting at {start:.3}s, by `Volume → Audio Seek`");

            video_player::play_audio(&path, volume, start, true);
            std::thread::sleep(Duration::from_millis(500));

            println!(
                "playing natively: {}, at {:?} of {:?} ({})",
                video_player::is_playing(),
                video_player::position(),
                video_player::duration(),
                if video_player::playing_path().as_deref() == Some(path.as_path()) {
                    "the file that was asked for"
                } else {
                    "not the file that was asked for"
                },
            );
            video_player::stop();
        }
    }
}

/// Stand-in for the player window mpv would draw in: a real window of this app's own, because the box a player window is carried to is readable only from the machine — `ensure_pinned_sibling_box` moves a window this app does not own and records no box anywhere a test can read.
///
/// A `STATIC` popup of the system class (nothing to register), created hidden via `a_window_of_the_suite_kept_back`; the stand-in never shows it, so only a placement under test can put it on screen.
///
/// A suite window kept hidden rather than shown (`src/ui/preview_window/tests.rs::a_window_of_the_suite_kept_back`): its box is on the desktop (what a placement is asked about), and any road that shows it gets a window composited as nothing that takes no activation.
unsafe fn stand_a_player_window(box_: ScreenRegion) -> HWND {
    use windows::core::w;

    // GOTCHA: pin's own creation ex-style (`WS_EX_TOOLWINDOW | WS_EX_TOPMOST`; cf. the preview
    // window create in `src/ui/preview_window/event_loop.rs` and `show_pinned_window`'s
    // `band_place`). On a machine refusing raises, `SetWindowPos(HWND_TOPMOST)` is honoured only
    // for a foreground-owning window: a plain popup stays in the ordinary band with the topmost bit
    // set but no order, so two stand-ins never order against each other. Born topmost, both are in
    // the band from the first placement.
    a_window_of_the_suite_kept_back(
        WS_EX_TOOLWINDOW | WS_EX_TOPMOST,
        w!("STATIC"),
        WS_POPUP,
        box_,
    )
}

/// Screen box of a window read back from the machine (`GetWindowRect` via `window_origin`) — the box `ensure_video_window_topmost` -> `place_player_window` asks for in its single `SetWindowPos`.
fn window_box_on_screen(hwnd: HWND) -> ScreenRegion {
    let (left, top, width, height) = window_origin(hwnd).expect("a window standing somewhere");
    (left, top, left + width, top + height)
}

/// Dragging an mpv pin by its chrome carries the player's window with the band on every step: mpv keeps drawing, so its window is the band's picture and nothing else stands in the band.
///
/// WHAT IT PROVES: `apply_pin_drag` moves the pin window, then `place_pinned_siblings` -> `ensure_pinned_sibling_box` moves the media sibling to the band's new box. For a film mpv draws, the player's window is the picture: a step that leaves it behind leaves the band's hole over bare desktop (video gone, desktop showing, video back when the drag ends). The player's window is stood in by a real suite window (`stand_a_player_window`) and its box is read back from the machine (`window_box_on_screen`), because nothing in this view records where a player window was placed. `note_player_process(0, MPV_IMAGE_NAME)` makes the recorded player mpv — the one condition `ensure_pinned_sibling_box`'s mpv arm reads (`video_process_image`) — and `VIDEO_PID` is left 0 so `ensure_video_window_topmost` skips `try_apply_noactivate_style` (its `pid != 0` guard).
///
/// WHY a plain test: it spawns no player and takes no real player window; the stand-in is a suite window and the player image is noted, so the loop is arithmetic plus a `SetWindowPos` per step. GOTCHA: it reads the live cursor (`step_the_pin_drag_by` anchors the drag behind `cursor_screen_point`), which is why it holds `POINTER_STAND_IN`.
///
/// `cargo test --lib a_dragged_mpv_pin_carries_its_players_window_on_every_move_step`
///
/// RED discriminates: the player's window left behind while the band moves — `ensure_video_window_topmost` holds placement off while the pin's chrome is up (`player_order` -> `Leave`: a visible window is left standing), and only `ensure_pinned_sibling_box`'s mpv arm keeps it moving with the band. GREEN under hide-the-player hypotheses (an `SW_HIDE` the mpv gate missed): a hidden window still reports its box via `window_origin` (`GetWindowRect` ignores visibility).
#[test]
fn a_dragged_mpv_pin_carries_its_players_window_on_every_move_step() {
    let _room = the_room_to_itself();
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let content = (100, 80, 420, 320);

    // Suite-window stand-in for the player's window; its box is read back off the machine.
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    // Whose window it is, as the placement reads it: the app writes the player down when it begins
    // one; nothing here begins one (`note_player_process`).
    note_player_process(0, MPV_IMAGE_NAME);

    // mpv route, chrome up: mpv keeps drawing and its window is the band's picture; a step that
    // leaves it behind exposes the desktop through the band's hole.
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    let previous_own = pin_is_its_own_window();
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("a-pin-whose-player-is-mpv.mkv");
    pin.transport.begun(30.0, true, false);
    stand_pin(Some(pin));
    // GOTCHA: own-window film pin, but the hosted path is not engaged (`VIDEO_PID` is 0 and no host
    // holds the player — `pin_film_host::the_pinned_player_was_begun_in_the_host`), so the top-level
    // player window is the picture the drag carries.
    pin_stands_in_its_own_window(true);

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    let hwnd = HWND(0x1000 as *mut _);
    let window = a_window_at(content);
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);

    assert!(
        pin_chrome_up(),
        "the caption the hand is on is up over the band"
    );

    for step in 1..=3 {
        let (dx, dy) = (step * 20, step * 10);
        step_the_pin_drag_by(dx, dy);

        // GOTCHA: `VIDEO_HWND` is process-global and a concurrent test can clear/overwrite it
        // (`clear_video_process_state`, `is_video_process_running`, `video_window_for`; the
        // no-activate monitor spawns no thread under cfg(test) — `ensure_noactivate_monitor`), so
        // re-store the stand-in right before `apply_pin_drag`.
        VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

        unsafe { apply_pin_drag(hwnd) };

        let band = pinned_content().expect("a pin with a media band");
        let carried = window_box_on_screen(player);
        assert_eq!(
            carried, band,
            "move {step}: the player's window is not where the band is — the film has been left \
             behind, and the band's hole is the desktop showing through"
        );
    }

    finish_pin_drag(hwnd, &window);

    unsafe { put_away_a_window_of_the_suite(player) };
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// Resize drag asks for the pin's band at press and release only, never on a step between.
///
/// Regression guarded: a `SetWindowPos` per pointer move. The band a pin belongs in comes from settings, not its box (`band_place`), so re-asserting it per step was a DWM reorder per move for a window already in the band it named. `begin_pin_drag` and `finish_pin_drag` place the pin in `band_place()`; `apply_pin_drag` never does. This reads both directions (setting off, then on) and the band a step leaves behind.
///
/// The window is a real suite window (the same stand-in the player placements use), because a band is a fact about a window and this view keeps no record of it: `window_holds_the_topmost_band` reads it from the machine.
#[test]
fn a_resize_drag_bands_the_pin_at_its_two_ends_and_not_on_a_step_between_them() {
    let _room = the_room_to_itself();
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_band = PIN_BAND_HELD.swap(false, Ordering::SeqCst);
    let always_on_top = pin_always_on_top();

    let content = (100, 80, 420, 320);
    // Real suite window, born topmost: the wrong band the test puts it in is the test's own doing,
    // so a band read after the press is this app's answer, not the window's creation.
    let pin_window = unsafe { stand_a_player_window(content) };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_window) },
        "the stand-in is born in the topmost band, so a window read as ordinary after the press \
         was put there by the drag"
    );

    // `Always On Top` off: the press and release own the band, a step does not. Put the window back
    // in the topmost band mid-drag by hand (any road that put it in a band `band_place` does not
    // name): a step that re-asked the band would take it away.
    let banded = |window: HWND| unsafe { window_holds_the_topmost_band(window) };
    let band_the_pin = |window: HWND, band: HWND| unsafe {
        let _ = SetWindowPos(
            window,
            band,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        let _ = DwmFlush();
    };

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    stand_pin(Some(overlay_pin(content, PinChrome::always())));

    let hwnd = pin_window;
    let window = a_window_at(content);
    begin_pin_drag(
        hwnd,
        &window,
        PinDragAction::Resize(edge(false, false, true, true)),
        true,
    );
    assert!(
        !banded(pin_window),
        "the press puts the pin in the band the setting names, which with `Always On Top` off is \
         the ordinary one"
    );

    band_the_pin(pin_window, HWND_TOPMOST);
    assert!(banded(pin_window), "the window is back in the wrong band");

    for step in 1..=3 {
        step_the_pin_drag_by(step * 12, step * 9);
        unsafe { apply_pin_drag(hwnd) };
        assert!(
            banded(pin_window),
            "step {step}: a step of a resize asked for the band again, which is a DWM reorder per \
             pointer move for a window already in it"
        );
    }

    finish_pin_drag(hwnd, &window);
    assert!(
        !banded(pin_window),
        "and the release is the other end the band is asked at: the pin goes back to the ordinary \
         band however a step left it"
    );

    // `Always On Top` on: same two ends, other direction. The window is put in the ordinary band
    // first, so each end's topmost read is the drag's answer.
    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = None;
    }
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    band_the_pin(pin_window, HWND_NOTOPMOST);
    assert!(
        !banded(pin_window),
        "the window is out of the band the setting names"
    );

    begin_pin_drag(
        hwnd,
        &window,
        PinDragAction::Resize(edge(false, false, true, true)),
        true,
    );
    assert!(
        banded(pin_window),
        "the press of a resize puts the pin in the topmost band where the setting asks for it"
    );
    step_the_pin_drag_by(8, 6);
    unsafe { apply_pin_drag(hwnd) };
    assert!(
        banded(pin_window),
        "and a step leaves the band it found alone"
    );
    finish_pin_drag(hwnd, &window);
    assert!(
        banded(pin_window),
        "and the release leaves the pin in the band the setting asks for"
    );

    if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
        *request = None;
    }
    unsafe { put_away_a_window_of_the_suite(pin_window) };
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
    }
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// With the pin's chrome up, only an mpv player window is moved with a dragged pin; every other placement answer stays as before.
///
/// WHY asked of the placement, not a drag: `ensure_pinned_sibling_box` moves the media sibling on one condition — `video_process_image() == MPV_IMAGE_NAME` — and the other answers belong to the hold-off. FFmpeg's window is left where it stands when visible (`player_order` -> `Leave` -> `put_a_player_that_is_not_on_screen_back`); a band with no player window (`VIDEO_HWND == 0`, every preview this app draws itself into its own window) has nothing to place. The mpv move travels without a raise (`SWP_NOZORDER` when already in the band, or inserted below the pin), so the pin stays over the film and no frame puts the film over the chrome. One drag covers the mpv arm (`a_dragged_mpv_pin_carries_its_players_window_on_every_move_step`); the rest are pinned here.
///
/// Both windows are suite stand-ins (`stand_a_player_window`) and `VIDEO_PID` is 0, so no player process is looked for and nothing on this machine is styled.
#[test]
fn only_an_mpv_players_window_is_placed_with_the_pins_chrome_up() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let moved = (200, 180, 520, 420);

    // Pin asked about: a chrome strip is up over the band — the hold-off the mpv film is the exception to.
    stand_pin(Some(overlay_pin(content, PinChrome::always())));

    let mpv_player = unsafe { stand_a_player_window(content) };
    let ffplay_player = unsafe { stand_a_player_window(content) };

    VIDEO_HWND.store(mpv_player.0 as isize, Ordering::SeqCst);
    note_player_process(0, MPV_IMAGE_NAME);
    ensure_pinned_sibling_box(moved);
    assert_eq!(
        window_box_on_screen(mpv_player),
        moved,
        "a film mpv is drawing is the band's picture, so its window travels with the band"
    );

    VIDEO_HWND.store(ffplay_player.0 as isize, Ordering::SeqCst);
    note_player_process(0, FFPLAY_IMAGE_NAME);
    // Shown, as the film this stands for is: the hold-off refuses FFmpeg's window the *place* only
    // while it is on screen; a hidden window is still put back in the band wherever the chrome is
    // (`put_a_player_that_is_not_on_screen_back`).
    unsafe {
        let _ = ShowWindow(ffplay_player, SW_SHOWNOACTIVATE);
    }
    ensure_pinned_sibling_box(moved);
    assert_eq!(
        window_box_on_screen(ffplay_player),
        content,
        "FFmpeg's window is refused where the band has moved to: a drag hides it, and the pin's \
         chrome covers the band it was standing in"
    );

    // No player window to place with `VIDEO_HWND == 0` — every preview this app draws into its own
    // window (the media engine's route: the band is this app's own pixels, not a hole onto another window).
    VIDEO_HWND.store(0, Ordering::SeqCst);
    note_player_process(0, MPV_IMAGE_NAME);
    assert!(
        !ensure_video_window_topmost(moved.0, moved.1, moved.2 - moved.0, moved.3 - moved.1),
        "the mpv arm finds no window of a player's to place, so it places nothing either"
    );

    unsafe {
        put_away_a_window_of_the_suite(mpv_player);
        put_away_a_window_of_the_suite(ffplay_player);
    }
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
}

/// What a hold-off still owes: a hidden player window goes back into the band (raise held off), while a window already on screen is left exactly where it stands.
///
/// WHY: `put_a_player_that_is_not_on_screen_back` sets a hidden `VIDEO_HWND` window into the band with `SWP_SHOWWINDOW | SWP_NOZORDER`; a band left empty shows the desktop, because the band's rows are this app's own alpha-1 transparent pixels painted for a player window to show through (`paint::film_band_is_hit_testable`). Visible windows are left untouched. A hidden player window arises from `src/ui/preview_window/pin_bubble.rs::hide_pinned_siblings` on collapse, from `src/ui/preview_window/pin_playback.rs::revalidate_shown_replacement` hiding a condemned replacement, or from a stand-in created hidden.
///
/// The window is a suite stand-in (`stand_a_player_window`), never shown by itself: the test asks whether the placement shows it, and at which box.
///
/// `cargo test --lib a_players_window_that_is_not_on_screen_is_put_back_in_the_band`
#[test]
fn a_players_window_that_is_not_on_screen_is_put_back_in_the_band() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let band = (200, 180, 520, 420);

    // Pin asked about: a chrome strip up over the band — the hold-off this hidden window is owed the band through.
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    let _ = take_pin_re_raises();

    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    note_player_process(0, FFPLAY_IMAGE_NAME);

    assert!(
        !ensure_video_window_topmost(band.0, band.1, band.2 - band.0, band.3 - band.1),
        "the hold-off is the raise, so nothing was raised over the strip the pin is showing"
    );
    assert!(
        unsafe { IsWindowVisible(player).as_bool() },
        "and the window is on screen: the band's own rows are transparent, so a window left hidden \
         in them is the desktop behind the pin"
    );
    assert_eq!(
        window_box_on_screen(player),
        band,
        "put at the box the band is in, which is the place the swap out of a park owes"
    );
    assert_eq!(
        take_pin_re_raises(),
        0,
        "and nothing was put back over a raise that was never made"
    );

    // A window already on screen is left exactly where it stands: with the chrome up the hold-off
    // refuses the place as well as the raise.
    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        content.2 - content.0,
        content.3 - content.1,
    );
    assert_eq!(
        window_box_on_screen(player),
        band,
        "a window that is on screen is not moved by a hold-off"
    );

    unsafe { put_away_a_window_of_the_suite(player) };
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
}

/// A collapsed pin places nothing: its band went with the window, so even a hidden film stays hidden rather than being put back into a band nobody can see.
///
/// INVARIANT: with a collapsed pin every road refuses to place a player window: `hide_pinned_windows` took the film off the screen at collapse, and `ensure_video_window_topmost` / `ensure_pinned_sibling_box` return early while `pin_is_collapsed()` (guarding even `put_a_player_that_is_not_on_screen_back`). A place at the pin's box would be a chrome-less film over Explorer beside the bubble. Both roads are asked here through the same stand-in: tick road `ensure_video_window_topmost`, drag road `ensure_pinned_sibling_box` (`src/ui/preview_window/pin_bubble.rs::hide_pinned_windows`).
#[test]
fn a_collapsed_pin_places_no_players_window() {
    use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_HIDE};

    let _room = the_room_to_itself();

    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let band = (200, 180, 520, 420);

    // Pin as a collapse leaves it: up, its window off the screen.
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    note_player_process(0, MPV_IMAGE_NAME);

    // Tick road, over a film still on screen.
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    assert!(
        !ensure_video_window_topmost(band.0, band.1, band.2 - band.0, band.3 - band.1),
        "a collapsed pin places nothing: the band went with the window, so the film stays where it stands"
    );
    assert_eq!(
        window_box_on_screen(player),
        content,
        "and a film on screen is not moved into a band nobody can see"
    );

    // Hidden film: with the pin collapsed the hold-off's put-back is skipped too, so it stays hidden.
    unsafe {
        let _ = ShowWindow(player, SW_HIDE);
    }
    assert!(
        !ensure_video_window_topmost(band.0, band.1, band.2 - band.0, band.3 - band.1),
        "a collapsed pin owes no band either: the place beside the bubble is a chrome-less film over Explorer"
    );
    assert!(
        !unsafe { IsWindowVisible(player).as_bool() },
        "so a hidden film stays hidden"
    );

    // Drag road asks the same question of the same pin: same answer.
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    ensure_pinned_sibling_box(band);
    assert_eq!(
        window_box_on_screen(player),
        content,
        "a drag's move carries nothing while the pin is collapsed"
    );

    unsafe { put_away_a_window_of_the_suite(player) };
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
}

/// Whether `hwnd` carries `WS_EX_TRANSPARENT` (click-through), read back off the window.
fn is_click_through(hwnd: HWND) -> bool {
    unsafe { GetWindowLongPtrW(hwnd, GWL_EXSTYLE) & WS_EX_TRANSPARENT.0 as isize != 0 }
}

/// A player begun while the pin is a bubble is taken off the screen by the monitor pass — the half of a collapse `hide_pinned_windows` cannot do: that call hides the window the collapse found, and a player begun afterwards (a walk's next file, an end-of-file step) puts up a window of its own that nothing else hides.
///
/// WHY: `apply_noactivate_to_hwnd` checks `pin_is_collapsed()` before the order hold-offs and hides the window; neither player takes a switch meaning "come up off the screen", so a film a walk lands on behind a bubble stands chrome-less at the pin's old box while the bubble beside it paints the same film from frames read from the file. A windowed pin is owed the opposite: the same pass leaves it visible (asserted here too), so the hide is the bubble's rule, not a fact about a player's window.
#[test]
fn a_collapsed_pin_takes_a_players_window_off_the_screen() {
    use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_HIDE};

    let _room = the_room_to_itself();

    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 80, 420, 320);
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    // Pin as a collapse leaves it, over a film a player just put its window up for.
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    note_player_process(0, MPV_IMAGE_NAME);
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    assert!(
        unsafe { IsWindowVisible(player).as_bool() },
        "the window is up, as a player leaves it: a film put up beside a bubble is the defect"
    );

    unsafe { apply_noactivate_to_hwnd(player) };
    assert!(
        !unsafe { IsWindowVisible(player).as_bool() },
        "and the monitor's pass takes it off the screen: the picture a bubble shows is the frames \
         read beside the player, and a chrome-less film beside it is a second picture of one film"
    );

    // Pin put back up: the same pass reaches no hide — chrome is up so `player_order` answers `Leave`
    // and the window stays visible — the hide above is the bubble's rule, not the monitor's.
    let mut up = take_pin_for_a_test().expect("the pin is up");
    up.collapsed = false;
    stand_pin(Some(up));
    unsafe {
        let _ = ShowWindow(player, SW_SHOWNOACTIVATE);
    }
    unsafe { apply_noactivate_to_hwnd(player) };
    assert!(
        unsafe { IsWindowVisible(player).as_bool() },
        "a windowed pin's film is the picture and is left on the screen under it"
    );

    unsafe {
        let _ = ShowWindow(player, SW_HIDE);
        put_away_a_window_of_the_suite(player);
    }
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
}

/// A player begun behind a bubble is begun off the desktop, so its window is never seen: the monitor's hide is a pass of a thread later, and a freshly shown window is a black rectangle over the desktop until then (`bubble_players_box`, `src/ui/preview_window/video_playback.rs`).
///
/// CONTRACT: only the place moves, not the size — a player renders at the size it was begun at, so the band's width is kept. With no pin or a non-collapsed pin the box is unchanged.
#[test]
fn a_player_begun_behind_a_bubble_is_begun_off_the_desktop() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let content = (100, 80, 420, 320);
    let width = content.2 - content.0;

    // No pin: a hover's player, at the box the preview was laid out at.
    stand_pin(None);
    assert_eq!(
        bubble_players_box(content.0, content.1, width),
        (content.0, content.1),
        "a hover's player is the picture and is begun where the preview was laid out"
    );

    // Pin window up: the film's window stands in the band, which is where it goes.
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    assert_eq!(
        bubble_players_box(content.0, content.1, width),
        (content.0, content.1),
        "a windowed pin's player is begun in the band it is watched in"
    );

    // Collapsed pin: same box, shifted wholly clear of every display.
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));

    let left = unsafe { GetSystemMetrics(SM_XVIRTUALSCREEN) };
    let (x, y) = bubble_players_box(content.0, content.1, width);
    assert_eq!(y, content.1, "only the place across the desktop moves");
    assert!(
        x + width < left,
        "a window of the band's own width wholly beyond the desktop's left edge ({x} + {width} \
         against {left}) is over no display at all, so a player that shows its window the moment it \
         has one shows nothing"
    );

    stand_pin(previous_pin);
}

/// A press on the film of a pin whose player is mpv moves the pin from the pin's own box.
///
/// Every other pin body already takes this road: a media press is the pin's by `pinned_content_is_the_pins`, and caption, buttons, edges and corners are asked first and win where drawn — the film is a handle, not a gesture of its own. Nothing is sent to the player: mpv's window is the film and is carried.
#[test]
fn a_press_on_the_film_of_an_mpv_pin_moves_the_pin_from_its_own_box() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let content = (100, 80, 420, 320);

    // mpv route with a pin's own file: the press leaves the film playing; the drag is a move of the
    // window it already has (`stand_mpv_in`).
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    let previous_own = pin_is_its_own_window();
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("a-film-mpv-draws.mkv");
    let caption = pin.caption;
    stand_pin(Some(pin));
    // GOTCHA: own-window film pin; no host is engaged (`VIDEO_PID` is 0), so the player's top-level
    // window is the picture the drag carries (`pin_film_host::the_pinned_player_was_begun_in_the_host`).
    pin_stands_in_its_own_window(true);

    // App writes the player down when it begins one; nothing here begins one (`note_player_process`).
    note_player_process(0, MPV_IMAGE_NAME);

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    // A point inside the picture below the caption strip: the caption is its own handle; this press
    // is the band's.
    let (x, y) = (content.0 + 10, content.1 + caption + 10);
    let hwnd = HWND(0x1000 as *mut _);
    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "a press on the picture is the pin's to act on, and mpv's film is the picture"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.pressed)),
        None,
        "and it is the picture's own road rather than the caption's: a press below the strip arms \
         no button, whatever is drawn there"
    );

    // The drag record `pinned_press` cannot show: it reads the machine through `Win32PinWindow` (real
    // cursor and live window box; a fake `hwnd` yields no box), so the drag is begun from a
    // test-named box and the record checked here.
    let window = a_window_at(content);
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);

    let drag = pin_state()
        .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
        .expect("the press began the pin's own drag");
    assert!(
        matches!(drag.action, PinDragAction::Move),
        "and what it began is a move of the window: no resume, no click-to-pause, nothing else"
    );
    assert_eq!(
        drag.window, content,
        "from the box the pin is standing at, which is the box the drag reports and the box the \
         window and the film are carried from"
    );
    assert_eq!(
        pinned_content(),
        Some(content),
        "and the band the press landed in is that same box"
    );

    finish_pin_drag(hwnd, &window);

    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A player window keeps the click-through style (`WS_EX_TRANSPARENT`) that lets a press on the film reach the pin (`paint::film_band_is_hit_testable`), across the roads that touch its ex-style.
///
/// The style list (`player_ex_style_for`) carries the bit, and the player's window is created without it. Roads asked: monitor re-assert (`apply_noactivate_to_hwnd`), a tick (`ensure_video_window_topmost`), a drag step (`apply_pin_drag` -> `place_pinned_siblings` -> `ensure_pinned_sibling_box`), and a re-assert over what the drag left. None may clear the bit.
///
/// GOTCHA: the pin's chrome is up here (`PinChrome::always()`), so the tick takes the `Leave` hold-off and the mpv arm of `ensure_pinned_sibling_box` moves the window without writing the ex-style; those two assertions prove the bit is preserved, not re-applied.
#[test]
fn a_players_window_keeps_its_click_through_style_through_a_tick_a_drag_and_a_re_assert() {
    let _room = the_room_to_itself();
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let content = (100, 80, 420, 320);
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);
    note_player_process(0, MPV_IMAGE_NAME);

    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.path = PathBuf::from("a-film-whose-window-is-clicked-through.mkv");
    stand_pin(Some(pin));

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    // The style list this app asserts on a player's window carries the bit; the roads below can only
    // keep it.
    assert!(
        player_ex_style_for(0) & WS_EX_TRANSPARENT.0 as isize != 0,
        "the style this app puts on a player's window is click-through among the rest"
    );

    // As a player creates its window: this app is the only thing that ever puts the bit on.
    unsafe { SetWindowLongPtrW(player, GWL_EXSTYLE, WS_EX_TOOLWINDOW.0 as isize) };
    assert!(
        !is_click_through(player),
        "a player's window is created without the bit, so what is asserted below is put there by \
         this app and not by the machine"
    );

    // Monitor road (`apply_noactivate_to_hwnd`).
    unsafe { apply_noactivate_to_hwnd(player) };
    assert!(
        is_click_through(player),
        "the monitor's re-assert is what puts the click-through style on"
    );

    // Tick road (`ensure_video_window_topmost`): hold-off path, must leave the bit.
    ensure_video_window_topmost(
        content.0,
        content.1,
        content.2 - content.0,
        content.3 - content.1,
    );
    assert!(
        is_click_through(player),
        "a tick re-asserts the three bits it knows about and leaves the rest of the style alone"
    );

    // Drag road, one step (`apply_pin_drag`).
    let hwnd = HWND(0x1000 as *mut _);
    let window = a_window_at(content);
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);
    assert!(pin_is_dragging(), "the hand is carrying the window");
    step_the_pin_drag_by(20, 10);

    // GOTCHA: `VIDEO_HWND` is process-global; a concurrent test can clear/overwrite it
    // (`video_window_for`/`is_video_process_running`/`clear_video_process_state`;
    // `ensure_noactivate_monitor` spawns no thread under cfg(test)), so re-store the stand-in right
    // before `apply_pin_drag`.
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    unsafe { apply_pin_drag(hwnd) };
    assert!(
        is_click_through(player),
        "and a drag's step carries the player's window without taking its click-through away, \
         which is what the band's press has to reach the pin through"
    );

    // Re-assert over what the drag left.
    unsafe { apply_noactivate_to_hwnd(player) };
    assert!(
        is_click_through(player),
        "a re-assert over a style this app last wrote keeps it"
    );

    finish_pin_drag(hwnd, &window);

    unsafe { put_away_a_window_of_the_suite(player) };
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A pinned mpv film is raised like every other film, and held off like every other film (`player_order`).
///
/// The band an mpv film stands in is the pin's own pixel (`paint::film_band_is_hit_testable`) and the player window is click-through (`player_ex_style_for`), so the press on the picture lands in the pin whatever band the player window is in. A player left outside the topmost band is covered by Explorer the moment the user clicks into it while the band over it keeps taking the press. Raise is asked on every road while nothing of the pin's own is drawn over the band, and the pin is put back over the raised film in the same placement (`place_player_window`).
///
/// Hold-offs (a strip of the pin's chrome, the volume popup, the card's menu) apply to mpv's film as to FFmpeg's: a raise there puts the film over the user's chrome and then the pin back over it — a two-step reorder that blinks the chrome, and for a menu blinks the panel on any raise landing between one `render_pin_menu` raise and the next. What keeps the film visible under them is mpv's own `--ontop` band (`src/ui/preview_window/video_launch.rs::mpv_args`); what keeps the press the pin's is the pin's own raise; what a moved band still owes is the place, which travels without a raise (`ensure_pinned_sibling_box`). The media engine's route paints its band into this app's own window and begins no player, so the decision never reaches it. This test asserts the decision only; the raisers that read it are asked in `a_pinned_mpv_film_is_placed_by_a_tick_a_drag_and_a_monitor_pass`.
#[test]
fn a_pinned_film_mpv_draws_is_raised_like_every_other_film() {
    assert_eq!(
        player_order(MPV_IMAGE_NAME, true, false, false, false),
        PlayerOrder::Raise,
        "an mpv pin's film is raised with nothing of the pin's own drawn over the band: the pin \
         is put back over it right after"
    );
    for (chrome_up, volume_open, menu_open, what) in [
        (
            true,
            false,
            false,
            "with a strip of the pin's chrome up over it",
        ),
        (false, true, false, "with the volume popup open over it"),
        (false, false, true, "with the card's menu up over it"),
    ] {
        assert_eq!(
            player_order(MPV_IMAGE_NAME, true, chrome_up, volume_open, menu_open),
            PlayerOrder::Leave,
            "an mpv pin's film is left exactly where it is {what}: a raise would put the film \
             over what the user is looking at and blink it, while mpv's own window holds the band \
             and the pin's own raise carries the press"
        );
    }

    assert_eq!(
        player_order(MPV_IMAGE_NAME, false, false, false, false),
        PlayerOrder::Raise,
        "the same film on a hover is raised as it always was: a hover must keep falling through to \
         what is behind it"
    );

    assert_eq!(
        player_order(FFPLAY_IMAGE_NAME, true, false, false, false),
        PlayerOrder::Raise,
        "an ffplay pin raises its player over the band as it always has"
    );
    for (chrome_up, volume_open, menu_open, what) in [
        (
            true,
            false,
            false,
            "while the pin's own chrome is drawn over the film",
        ),
        (false, true, false, "while the volume popup is open over it"),
        (false, false, true, "while the card's menu floats over it"),
    ] {
        assert_eq!(
            player_order(FFPLAY_IMAGE_NAME, true, chrome_up, volume_open, menu_open),
            PlayerOrder::Leave,
            "an ffplay pin's player is left exactly where it is {what}: on that route the band is \
             that very window, and a raise would bury what this app is drawing there"
        );
    }
}
/// A player window's asserted style (`player_ex_style_for`) includes the topmost bit when `!pinned()` (hover) or `pin_holds_the_front()` (Always On Top or following band), and keeps the click-through bit besides.
///
/// Topmost keeps a film above ordinary windows (Explorer and anything the user activates), so the band painted over it is not a band over a hidden film. The press on the picture is the pin's because the band is the pin's own pixel and the pin is put back over the raised film (`paint::film_band_is_hit_testable`, `place_player_window`), so the style must not drop `WS_EX_TRANSPARENT`. Raise half: `a_pinned_players_placement_puts_the_pin_back_over_it`; style half: this test.
#[test]
fn a_players_window_is_asserted_topmost() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    stand_pin(Some(overlay_pin((100, 80, 420, 320), PinChrome::always())));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
        config.pin_update_move_to_top = true;
    }
    assert!(
        pin_holds_the_front(),
        "a pin that is Always On Top holds the band, and that is the band the film is asserted into"
    );

    let a_style_the_player_needs = 0x0004_0000isize;
    let asserted = player_ex_style_for(WS_EX_TOPMOST.0 as isize | a_style_the_player_needs);

    assert_eq!(
        asserted & WS_EX_TOPMOST.0 as isize,
        WS_EX_TOPMOST.0 as isize,
        "a player's window is asserted topmost: anything less and the film is under the first \
         ordinary window the user activates, while the band over it goes on taking the press"
    );
    assert_eq!(
        asserted & a_style_the_player_needs,
        a_style_the_player_needs,
        "and every style the player itself needs is kept"
    );
    assert_ne!(
        asserted & WS_EX_TRANSPARENT.0 as isize,
        0,
        "and the click-through bit with it, which is what a press on the film reaches the pin \
         through"
    );

    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A pinned mpv film is placed where its band is through the roads that put a player window somewhere.
///
/// The tick (`ensure_video_window_topmost`) and the monitor pass (`apply_noactivate_to_hwnd`) each read `player_order` and record the answer in the thread-local `LAST_PLAYER_ORDER` (`last_player_order`), because a test run has no screen to read a z-order from. A drag step (`apply_pin_drag`) goes through `ensure_pinned_sibling_box`'s mpv arm, which moves the window without calling `player_order` (order left alone, `SWP_NOZORDER`), so its assertion shows the thread-local was not overwritten with `Leave`; the carry itself is pinned by `a_dragged_mpv_pin_carries_its_players_window_on_every_move_step`. A `Leave` from either raiser is the fault this catches: a film left standing is under Explorer when the user clicks into it while the band above keeps taking the press. What the answer does with the placement is `a_pinned_players_placement_puts_the_pin_back_over_it`.
#[test]
fn a_pinned_mpv_film_is_placed_by_a_tick_a_drag_and_a_monitor_pass() {
    let _room = the_room_to_itself();
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let content = (100, 80, 420, 320);

    // mpv route under a pin whose chrome is down: the band and the film, nothing of the pin's own over it.
    note_player_process(0, MPV_IMAGE_NAME);
    stand_ffplay_in(Some(false));
    stand_mpv_in(Some(true));
    stand_video_engine_in(Some((VideoEngine::Mpv, true)));
    let mut pin = overlay_pin(
        content,
        PinChrome {
            caption: false,
            bar: false,
            until: None,
        },
    );
    pin.path = PathBuf::from("a-film-the-pin-stands-above.mkv");
    pin.transport.begun(30.0, true, false);
    stand_pin(Some(pin));

    let mut video = create_loading_media(320, 240);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    // Tick's own re-assertion.
    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        content.2 - content.0,
        content.3 - content.1,
    );
    assert_eq!(
        last_player_order(),
        Some(PlayerOrder::Raise),
        "the tick's re-assertion raises a pinned mpv film over every ordinary window, and the pin \
         is put back over it with it"
    );

    // Monitor's pass, the one nobody can hold off from outside.
    let hwnd = HWND(0x1000 as *mut _);
    unsafe { apply_noactivate_to_hwnd(hwnd) };
    assert_eq!(
        last_player_order(),
        Some(PlayerOrder::Raise),
        "and the monitor's own pass, which no caller can hold off, raises it out of Explorer's \
         reach the same way"
    );

    // Drag's move: the player travels with the band rather than being left behind it.
    let window = a_window_at(content);
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);
    step_the_pin_drag_by(10, 10);
    unsafe { apply_pin_drag(hwnd) };
    assert_eq!(
        last_player_order(),
        Some(PlayerOrder::Raise),
        "and a drag's move takes the film with the band: a window left behind a band that has \
         moved is the desktop showing through the hole"
    );
    finish_pin_drag(hwnd, &window);

    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_mpv_in(None);
    stand_ffplay_in(None);
    stand_video_engine_in(None);
    stand_pin(previous_pin);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A player window raise puts the pin back over it — and a hover's raise, or an answer that places nothing, does not.
///
/// Which of two topmost windows is in front is the window manager's answer and a test run has no screen, so the test counts the decision where it is made (`place_player_window`, `take_pin_re_raises`). The pin must be put back because the film would otherwise cover the pin's own pixels in the band: caption, transport bar and the press on the picture.
///
/// The non-raise answers are asked too, which is why the count is taken at the raisers rather than of `player_order`: a `Leave` never reaches `place_player_window` (both raisers refuse it first), and a hover's raise has no pin to put over anything.
#[test]
fn a_pinned_players_placement_puts_the_pin_back_over_it() {
    let _room = the_room_to_itself();

    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    let previous_image = video_process_image();
    let previous_pin = take_pin_for_a_test();
    let always_on_top = pin_always_on_top();
    // Re-raise concerns a topmost pair: with Always On Top off the film goes *below* the pin, so
    // there is nothing to put the pin back over (`place_player_window`).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }

    let content = (100, 80, 420, 320);
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    let _ = take_pin_re_raises();

    // Pinned mpv film with no pin chrome up: raised, and the pin put back over it in the same
    // placement — which is where the pin's chrome is drawn.
    note_player_process(0, MPV_IMAGE_NAME);
    stand_pin(Some(overlay_pin(
        content,
        PinChrome {
            caption: false,
            bar: false,
            until: None,
        },
    )));
    assert!(
        ensure_video_window_topmost(
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1,
        ),
        "the band the player's window stands in is placed while nothing of the pin's own is up"
    );
    assert_eq!(
        take_pin_re_raises(),
        1,
        "and the pin is put back over the film it raised: the pin's chrome and the press on the \
         picture are a raise of the pin's own window and not a fact about the film"
    );

    // Hover: same raise, nothing to put over it.
    stand_pin(None);
    let _ = ensure_video_window_topmost(
        content.0,
        content.1,
        content.2 - content.0,
        content.3 - content.1,
    );
    assert_eq!(
        take_pin_re_raises(),
        0,
        "a hover's player is raised and nothing is put over it: there is no pin standing there"
    );

    // An answer that places nothing is followed by nothing: either player's window with the pin's
    // chrome up is held off before placement (`player_order`).
    note_player_process(0, FFPLAY_IMAGE_NAME);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    assert!(
        !ensure_video_window_topmost(
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1,
        ),
        "a strip of the pin's chrome holds FFmpeg's own window off: the band that route stands in \
         is that very window, so a raise would cover what the user is looking at"
    );
    assert_eq!(
        take_pin_re_raises(),
        0,
        "and nothing was placed, so nothing was put back over anything"
    );

    // mpv film with the same strip up is held off the same way: a raise would blink the chrome,
    // mpv's own window holds the band, the pin's own raise carries the press; a moved band is placed
    // without a raise (`ensure_pinned_sibling_box`).
    note_player_process(0, MPV_IMAGE_NAME);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    assert!(
        !ensure_video_window_topmost(
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1,
        ),
        "a strip of the pin's chrome holds mpv's film off too: a raise would put the film over \
         the chrome for a frame, and the place a moved band owes travels without one"
    );
    assert_eq!(
        take_pin_re_raises(),
        0,
        "and nothing was placed, so nothing was put back over anything either"
    );

    // Card menu is the same kind of hold-off for its own window: raises are `render_pin_menu`'s own;
    // a raise here would leave the film over the panel until the next one, the blink a hand reads off
    // the rows (`pin_menu_open`).
    note_player_process(0, MPV_IMAGE_NAME);
    let mut with_menu = overlay_pin(
        content,
        PinChrome {
            caption: false,
            bar: false,
            until: None,
        },
    );
    with_menu.menu.open = true;
    stand_pin(Some(with_menu));
    assert!(
        !ensure_video_window_topmost(
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1,
        ),
        "the card's menu holds the film off too: a raise puts the film over the panel the user is \
         reading"
    );
    assert_eq!(
        take_pin_re_raises(),
        0,
        "and nothing was placed, so nothing was put back over the panel either"
    );

    unsafe { put_away_a_window_of_the_suite(player) };
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
    }
}

/// `player_stands_over_the_pin` answers whether the player window currently stands over the pin in the live z-order — not app bookkeeping, and it changes without this app acting, because mpv re-raises its own `--ontop` band (`player_stands_over_the_pin`, `src/ui/preview_window/video_launch.rs::mpv_args`).
///
/// Two suite windows are what the answer is read off. Both raisers put the film *under* the pin and leave it there, so the covered state is not reached by any placement road; it is put in here by raising the film, and the two answers are asked against each other. RED discriminates: a wrong-direction z-order walk answers `true` for the order both raisers leave (a pin raise per tick — the churn hold-offs exist for), or `false` for a film over the chrome (chrome left under the film until the pointer asks for a strip again).
///
/// `cargo test --lib the_player_stands_over_the_pin_only_while_it_is_raised_over_it`
#[test]
fn the_player_stands_over_the_pin_only_while_it_is_raised_over_it() {
    use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_HIDE};

    let _room = the_room_to_itself();

    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);

    let content = (100, 80, 420, 320);
    let pin = unsafe { stand_a_player_window(content) };
    let player = unsafe { stand_a_player_window(content) };
    VIDEO_HWND.store(player.0 as isize, Ordering::SeqCst);

    // Raise asked of the machine the way `place_player_window` asks it: top of the band for a window
    // already in it, its own box, on screen — a window never shown covers nothing (the stand-in's
    // answer further down).
    unsafe fn raise(hwnd: HWND, content: ScreenRegion) {
        let _ = SetWindowPos(
            hwnd,
            HWND_TOPMOST,
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1,
            SWP_NOACTIVATE | SWP_SHOWWINDOW,
        );
    }

    // Getting a window into the topmost band at all is two raises: the first `HWND_TOPMOST` puts a
    // window not yet topmost at the *foot* of the band; the second is the ordering raise both raisers
    // make (`place_player_window`). Both app windows are in the band from their first placement, so
    // each stand-in is put in that state before their order is asked.
    unsafe fn make_topmost(hwnd: HWND, content: ScreenRegion) {
        raise(hwnd, content);
        raise(hwnd, content);
    }

    // Order both raisers leave: the film placed, the pin put back over it.
    unsafe {
        make_topmost(player, content);
        make_topmost(pin, content);
    }
    assert!(
        !unsafe { player_stands_over_the_pin(pin) },
        "a film under the pin is the order every placement leaves standing, and a raise of the pin \
         for it is a raise the chrome already has"
    );

    // Film standing itself back over the pin, as mpv's own band does from its first frame: with a
    // chrome strip up the pin owes a raise (the chrome block's raise).
    unsafe { raise(player, content) };
    assert!(
        unsafe { player_stands_over_the_pin(pin) },
        "a film raised over the pin is the one that covers the caption and the transport bar the \
         pin draws into the band over it"
    );

    // Pin put back over the film: film under it again, nothing to raise until the film stands up again.
    unsafe { raise(pin, content) };
    assert!(
        !unsafe { player_stands_over_the_pin(pin) },
        "the pin's own raise is what puts it back over the film, and the answer is the order that \
         raise left standing"
    );

    // Hidden film window covers nothing — the answer a drag's moves owe while hidden
    // (`player_stands_over_the_pin`).
    unsafe {
        raise(player, content);
        let _ = ShowWindow(player, SW_HIDE);
    }
    assert!(
        !unsafe { player_stands_over_the_pin(pin) },
        "a hidden film stands over nothing, whatever its place in the band"
    );

    // No player window at all (`VIDEO_HWND` = 0): a hover, or the media engine painting this app's own rows.
    VIDEO_HWND.store(0, Ordering::SeqCst);
    assert!(
        !unsafe { player_stands_over_the_pin(pin) },
        "no player's window is nobody standing over the pin"
    );

    unsafe {
        put_away_a_window_of_the_suite(player);
        put_away_a_window_of_the_suite(pin);
    }
    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
}

/// Pure rule `the_engines_window` (`src/ui/preview_window/pin_drag.rs`): a window the engine's browser owns is the page, whatever the host's tree answers for.
///
/// The third case is the one that matters: a press on a picture was read as somebody else's window because the browser's window is not a child of the host in the tree the walk sees, and the pin stayed put on a click meant to bring it forward.
#[test]
fn a_window_of_the_engines_browser_is_the_page() {
    // Host window itself, and a window drawn inside it (child).
    assert!(the_engines_window(true, false, 4242, 4242));
    assert!(the_engines_window(false, true, 0, 4242));
    // Browser's own window (matching browser pid), which the host's tree does not answer for.
    assert!(the_engines_window(false, false, 4242, 4242));
    // Another program's window, an unknown browser pid (0 never matches), and nothing at all.
    assert!(!the_engines_window(false, false, 9001, 4242));
    assert!(!the_engines_window(false, false, 4242, 0));
    assert!(!the_engines_window(false, false, 0, 0));
}

/// Time one arrow press takes to reach the screen on a pinned page: hook count, loop wake, caret settle and the frame that shows it.
///
/// Pins a page the way the pin key pins one (real hover, real low-level key count via `src/shell/key_input.rs`, real loop) and sends an arrow to the desktop with `SendInput`, so it measures what a hand pays. Caret is watched on the media's text state (`text_caret::caret_now`), the frame on `PIN_PAINTS` — incremented at the end of `render_pinned_preview_at`, even when `UpdateLayeredWindow` fails (`src/ui/preview_window/paint.rs::PIN_PAINTS`), and not by hover paints. A press whose count moved but whose paint did not is a press the loop has not answered.
///
/// Ignored; driven by `RHP_APP_PROBE` naming a text file to pin, else a generated page.
/// `cargo test -- --ignored --nocapture pin_text_caret_lag_probe`
#[test]
#[ignore = "pins a page and drives the desktop's keyboard"]
fn pin_text_caret_lag_probe() {
    let _room = the_room_to_itself();

    let path = match std::env::var("RHP_APP_PROBE") {
        Ok(path) => PathBuf::from(path),
        Err(_) => {
            let path = std::env::temp_dir().join("rhp-caret-probe.txt");
            let text: String = (0..4000)
                .map(|line| format!("    let value_{line} = compute({line}) * 3 + 17;\n"))
                .collect();
            std::fs::write(&path, text).expect("a written page");
            path
        }
    };

    std::thread::spawn(run_preview_window);
    std::thread::sleep(Duration::from_millis(500));
    show_preview(&path, 200, 200, None);

    // Hover carries no caret: `text_state` is built only when `TextPreviewOptions::full_mode` is set,
    // and hover's is `pinned()` false (`src/ui/preview_window/media_data.rs::current_text_options`);
    // the pin is what puts a page on screen with one.
    let mut hovered = false;
    for _ in 0..100 {
        std::thread::sleep(Duration::from_millis(50));
        if CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type))
            == Some(MediaType::Text)
        {
            hovered = true;
            break;
        }
    }
    assert!(hovered, "the file never reached the preview as text");

    crate::shell::key_input::spawn_key_watcher();
    crate::shell::key_input::refresh();
    std::thread::sleep(Duration::from_millis(200));
    send_pin_key();

    let mut up = false;
    for _ in 0..50 {
        std::thread::sleep(Duration::from_millis(50));
        if pinned() {
            up = true;
            break;
        }
    }
    assert!(up, "the pin never came up");

    let mut shown = false;
    for _ in 0..100 {
        std::thread::sleep(Duration::from_millis(50));
        if TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) {
            shown = true;
            break;
        }
    }
    if !shown {
        let kind = CURRENT_MEDIA.lock().ok().and_then(|m| {
            m.as_ref().map(|m| {
                format!(
                    "{:?} loading={} text_state={} lines={}",
                    m.media_type,
                    m.media_type.is_loading(),
                    m.text_state.is_some(),
                    m.text_state.as_ref().map(|s| s.lines.len()).unwrap_or(0),
                )
            })
        });
        println!("nothing shown: media {kind:?}");
    }
    assert!(shown, "the page never reached the preview");
    std::thread::sleep(Duration::from_millis(300));

    // The pin takes the keyboard on its press, and a page's arrows are the pin's only while the caret
    // is in it — press the page as a hand would, which puts the keyboard in the pin.
    let content = pinned_content().expect("a pinned page");
    send_pointer_to((content.0 + content.2) / 2, (content.1 + content.3) / 2);
    std::thread::sleep(Duration::from_millis(120));
    send_left_button(true);
    std::thread::sleep(Duration::from_millis(120));
    send_left_button(false);
    std::thread::sleep(Duration::from_millis(300));

    println!(
        "foreground {:?} pinned window {:?}",
        unsafe { GetForegroundWindow() },
        pinned_window(),
    );

    // Idle paint rate says which cadence band this page is in (`wait_before_the_next_tick`).
    let idle_before = PIN_PAINTS.load(Ordering::Relaxed);
    std::thread::sleep(Duration::from_millis(1000));
    let idle = PIN_PAINTS.load(Ordering::Relaxed) - idle_before;
    println!("idle paints in a second: {idle}");

    let counted_before = crate::app::seam::pin_key_counted();
    let mut caret_ms = Vec::new();
    let mut paint_ms = Vec::new();
    for _ in 0..12 {
        let before_caret = text_caret::caret_now();
        let before_paints = PIN_PAINTS.load(Ordering::Relaxed);
        let began = Instant::now();
        send_key_down(0x28);
        while began.elapsed() < Duration::from_millis(500) {
            if text_caret::caret_now() != before_caret {
                caret_ms.push(began.elapsed().as_secs_f64() * 1e3);
                break;
            }
            std::thread::sleep(Duration::from_micros(50));
        }
        while began.elapsed() < Duration::from_millis(500) {
            if PIN_PAINTS.load(Ordering::Relaxed) > before_paints {
                paint_ms.push(began.elapsed().as_secs_f64() * 1e3);
                break;
            }
            std::thread::sleep(Duration::from_micros(50));
        }
        send_key_up(0x28);
        std::thread::sleep(Duration::from_millis(120));
    }

    println!(
        "caret settled after {caret_ms:?} ms (the hook counted {})",
        crate::app::seam::pin_key_counted() - counted_before
    );
    println!("frame painted after {paint_ms:?} ms");

    // Scrolling presses: the one that re-lays the page out. Prints first_line/visible_lines, times
    // the scrolled frame render three times, then measures 12 arrow-down presses (caret settle, paint).
    let (first, visible) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| (state.first_line, state.visible_lines))
        })
        .expect("a page");
    println!("first line {first}, {visible} lines on the page");
    if let Some((path, options, screen_height, width, height, first_line, selection, find)) =
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media.as_ref().and_then(|media| {
                media.text_state.as_ref().map(|state| {
                    (
                        state.path.clone(),
                        state.options,
                        state.screen_height,
                        state.width,
                        state.height,
                        state.first_line,
                        state.selection,
                        state.find.highlights(),
                    )
                })
            })
        })
    {
        for _ in 0..3 {
            let t = Instant::now();
            let frame = text_preview::render_scrolled_held(
                None,
                &path,
                first_line,
                width,
                height,
                screen_height,
                options,
                selection,
                find.clone(),
            );
            let took = t.elapsed();
            println!(
                "frame {width}x{height}: {took:?}, {} lines, first {}",
                frame.as_ref().map(|frame| frame.lines.len()).unwrap_or(0),
                frame.as_ref().map(|frame| frame.first_line).unwrap_or(0),
            );
        }
    }
    let mut scrolled_ms = Vec::new();
    for _ in 0..12 {
        let before_caret = text_caret::caret_now();
        let before_paints = PIN_PAINTS.load(Ordering::Relaxed);
        let before_frames = text_preview::frame_render_count();
        let before_shifted = text_preview::shifted_frame_count();
        let began = Instant::now();
        send_key_down(0x28);
        while began.elapsed() < Duration::from_millis(500) {
            if text_caret::caret_now() != before_caret {
                break;
            }
            std::thread::sleep(Duration::from_micros(50));
        }
        while began.elapsed() < Duration::from_millis(500) {
            if PIN_PAINTS.load(Ordering::Relaxed) > before_paints {
                let took = began.elapsed().as_secs_f64() * 1e3;
                let frames = text_preview::frame_render_count() - before_frames;
                let shifted = text_preview::shifted_frame_count() - before_shifted;
                let (first, caret) = CURRENT_MEDIA
                    .lock()
                    .ok()
                    .and_then(|media| {
                        media.as_ref().and_then(|media| {
                            media
                                .text_state
                                .as_ref()
                                .map(|state| (state.first_line, state.caret.map(|place| place.0)))
                        })
                    })
                    .unwrap_or((0, None));
                println!(
                    "  scroll press {took:.2} ms, {frames} frames ({shifted} shifted), first {first}, caret {caret:?}"
                );
                scrolled_ms.push(took);
                break;
            }
            std::thread::sleep(Duration::from_micros(50));
        }
        send_key_up(0x28);
        std::thread::sleep(Duration::from_millis(120));
    }
    println!("scrolling presses painted after {scrolled_ms:?} ms");

    // Held arrow (a hand going a page down rather than a line): thirty presses at auto-repeat rate,
    // then nothing. Counts where the caret was at release and how long after that it was still moving.
    let line_now = || text_caret::caret_now().map(|place| place.0);
    let began = Instant::now();
    let from = line_now();
    for _ in 0..30 {
        send_key_down(0x28);
        std::thread::sleep(Duration::from_millis(25));
    }
    send_key_up(0x28);
    let at_release = line_now();
    let mut reached = None;
    let mut last = at_release;
    let mut still_at = Instant::now();
    while began.elapsed() < Duration::from_millis(3000) {
        std::thread::sleep(Duration::from_millis(5));
        let now = line_now();
        if now != last {
            last = now;
            still_at = Instant::now();
        }
        if reached.is_none() && now == at_release.map(|line| line + 30) {
            reached = Some(began.elapsed());
        }
        if still_at.elapsed() > Duration::from_millis(120) {
            break;
        }
    }
    println!(
        "held arrow: line {from:?} -> {at_release:?} at release (30 presses), stopped at {last:?}          {:.0} ms after the burst",
        still_at.saturating_duration_since(Instant::now()).as_secs_f64() * 0.0
            + (began.elapsed().as_secs_f64() * 1e3),
    );
    println!("  thirty lines reached after {reached:?}");
}

fn send_key_down(vk: u16) {
    use windows::Win32::UI::Input::KeyboardAndMouse::KEYBD_EVENT_FLAGS;
    send_a_key(vk, KEYBD_EVENT_FLAGS(0));
}

fn send_key_up(vk: u16) {
    use windows::Win32::UI::Input::KeyboardAndMouse::KEYBD_EVENT_FLAGS;
    send_a_key(vk, KEYBD_EVENT_FLAGS(0x0002));
}

fn send_a_key(vk: u16, flags: windows::Win32::UI::Input::KeyboardAndMouse::KEYBD_EVENT_FLAGS) {
    use windows::Win32::UI::Input::KeyboardAndMouse::{KEYBDINPUT, VIRTUAL_KEY};

    send_inputs(&[INPUT {
        r#type: INPUT_TYPE(1),
        Anonymous: INPUT_0 {
            ki: KEYBDINPUT {
                wVk: VIRTUAL_KEY(vk),
                wScan: 0,
                dwFlags: flags,
                time: 0,
                dwExtraInfo: 0,
            },
        },
    }]);
}
