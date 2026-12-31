use super::pin_input::{take_relayout_request, CapturingWindow};
use super::*;
use std::collections::BTreeMap;

// WS-M frame-truth regression suite: a swap (the pin shown another file) must leave pin and
// window state so a box change repairs nothing and the next hand action (caption button,
// title-bar drag, transport press, resize edge) lands on geometry that agrees with what draws.
//
// INVARIANT: the state dump (`pin_state_dump`) after a swap (B) equals the dump after that swap
// followed by a maximize and a restore (C) — `difference(&b, &c)` is empty; `A vs B` is exactly
// the swap-owned fields pinned in `a_swap_leaves_the_state_a_box_change_leaves`.
// Harness: tests take `the_room_to_itself`, use `CapturingWindow`/`RecordedPinWindow` and
// published-by-name pids; no real player is spawned.

/// Reports `PinTransport::started` as `"running"`/`"none"`; it holds an `Instant` clock base
/// (`Option<(Instant, f64)>`), so the dump must not print a value that differs on every reading.
fn playing(transport: &PinTransport) -> &'static str {
    match transport.started {
        Some(_) => "running",
        None => "none",
    }
}

/// `UNIT: seconds`; 3-decimal formatting for an optional transport time (`"none"` for `None`) so
/// two dumps compare equal across runs.
fn rounded(value: Option<f64>) -> String {
    value
        .map(|value| format!("{:.3}", value))
        .unwrap_or_else(|| "none".to_string())
}

fn box_of(box_: ScreenRegion) -> String {
    format!("{:?}", box_)
}

/// Snapshot of the standing pin (`pin.*`) and process statics (`static.*`) as `name -> value`
/// strings, sorted for a stable diff.
///
/// WHY map not struct: `difference` yields the disagreeing field names, not two structs to
/// compare by eye.
fn pin_state_dump() -> BTreeMap<String, String> {
    let mut out = BTreeMap::new();

    // ORDER: the PIN_STATE guard is scoped to this block and dropped before any `static.*` read;
    // helpers such as `pin_volume_open` re-lock PIN_STATE and `std::sync::Mutex` is not
    // re-entrant. The `pin.volume.*` fields above are read from the locked `pin` directly.
    {
        let pinned = pin_state();
        let pin = pinned.as_ref().and_then(|pinned| pinned.pin());
        let Some(pin) = pin else {
            out.insert("pin".to_string(), "down".to_string());
            return out;
        };

        out.insert("pin.path".into(), format!("{:?}", pin.path));
        out.insert("pin.content".into(), box_of(pin.content));
        out.insert("pin.window_box".into(), box_of(pin.window_box()));
        out.insert("pin.window_size".into(), format!("{:?}", pin.window_size()));
        out.insert("pin.bound".into(), format!("{:?}", pin.bound));
        out.insert(
            "pin.restore".into(),
            box_of(pin.restore.unwrap_or((-1, -1, -1, -1))),
        );
        out.insert("pin.dpi".into(), pin.dpi.to_string());
        out.insert("pin.frame".into(), format!("{:?}", pin.frame));
        out.insert("pin.caption".into(), pin.caption.to_string());
        out.insert("pin.transport_bar".into(), pin.transport_bar.to_string());
        out.insert("pin.transport_live".into(), pin.transport_live.to_string());
        out.insert("pin.overlay".into(), pin.overlay.to_string());
        out.insert("pin.hides_chrome".into(), pin.hides_chrome.to_string());
        out.insert("pin.chrome.caption".into(), pin.chrome.caption.to_string());
        out.insert("pin.chrome.bar".into(), pin.chrome.bar.to_string());
        out.insert("pin.chrome.until".into(), format!("{:?}", pin.chrome.until));
        out.insert("pin.collapsed".into(), pin.collapsed.to_string());
        out.insert(
            "pin.bubble_pause".into(),
            format!("{:?}", pin.bubble_pause.is_some()),
        );
        out.insert("pin.hovered".into(), format!("{:?}", pin.hovered));
        out.insert("pin.pressed".into(), format!("{:?}", pin.pressed));
        out.insert(
            "pin.dragging".into(),
            pin.dragging
                .as_ref()
                .map(|drag| match drag.action {
                    PinDragAction::Move => "move".to_string(),
                    PinDragAction::Resize(_) => "resize".to_string(),
                    PinDragAction::Pan { .. } => "pan".to_string(),
                })
                .unwrap_or_else(|| "none".to_string()),
        );
        out.insert("pin.tooltip.app".into(), pin.tooltip.default_app.clone());
        out.insert(
            "pin.tooltip.button".into(),
            format!("{:?}", pin.tooltip.button),
        );
        out.insert(
            "pin.audio_hovered".into(),
            format!("{:?}", pin.audio_hovered),
        );
        out.insert(
            "pin.audio_pressed".into(),
            format!("{:?}", pin.audio_pressed),
        );

        out.insert("pin.volume.level".into(), pin.volume.level.to_string());
        out.insert("pin.volume.audio".into(), pin.volume.audio.to_string());
        out.insert("pin.volume.open".into(), pin.volume.open.to_string());
        out.insert(
            "pin.volume.dragging".into(),
            pin.volume.dragging.to_string(),
        );
        out.insert(
            "pin.volume.playing_at".into(),
            pin.volume.playing_at.to_string(),
        );

        out.insert(
            "pin.transport.duration".into(),
            rounded(pin.transport.duration),
        );
        out.insert(
            "pin.transport.started".into(),
            playing(&pin.transport).to_string(),
        );
        out.insert(
            "pin.transport.paused_at".into(),
            rounded(pin.transport.paused_at),
        );
        out.insert(
            "pin.transport.pending_hold".into(),
            pin.transport.pending_hold.to_string(),
        );
        out.insert(
            "pin.transport.seeking".into(),
            rounded(pin.transport.seeking),
        );
        out.insert(
            "pin.transport.hovered".into(),
            format!("{:?}", pin.transport.hovered),
        );
        out.insert(
            "pin.transport.pressed".into(),
            format!("{:?}", pin.transport.pressed),
        );
        out.insert(
            "pin.transport.subtitle".into(),
            format!("{:?}", pin.transport.subtitle),
        );
    }

    out.insert(
        "static.PIN_PENDING_RELAUNCH".into(),
        format!(
            "{:?}",
            pending_pinned_relaunch().map(|pending| (pending.pid, pending.generation))
        ),
    );
    out.insert(
        "static.PIN_PLAYER_GENERATION".into(),
        current_pinned_generation().to_string(),
    );
    out.insert(
        "static.VIDEO_PID".into(),
        VIDEO_PID.load(Ordering::SeqCst).to_string(),
    );
    out.insert(
        "static.VIDEO_HWND".into(),
        VIDEO_HWND.load(Ordering::SeqCst).to_string(),
    );
    out.insert(
        "static.PIN_ARC".into(),
        PIN_ARC.load(Ordering::SeqCst).to_string(),
    );
    out.insert("static.PIN_BOX_REQUEST".into(), {
        let request = PIN_BOX_REQUEST
            .lock()
            .unwrap_or_else(|held| held.into_inner());
        format!("{:?}", *request)
    });
    out.insert(
        "static.CURRENT_MEDIA".into(),
        format!("{:?}", current_media_type()),
    );

    out
}

/// Names present in both dumps with differing values, as `name: left | right`; keys present on
/// only one side are ignored.
fn difference(left: &BTreeMap<String, String>, right: &BTreeMap<String, String>) -> Vec<String> {
    left.iter()
        .filter_map(|(name, value)| match right.get(name) {
            Some(other) if other != value => Some(format!("{name}: {value} | {other}")),
            _ => None,
        })
        .collect()
}

/// Puts a loading `MediaType::Video` media at `width`x`height` in `CURRENT_MEDIA` (the kind slot
/// `take_up_pinned_window_with_facts` reads) and returns the media it replaced.
fn stand_a_video(width: u32, height: u32) -> Option<MediaData> {
    stand_a_kind(width, height, MediaType::Video)
}

/// Puts a loading `MediaType::StaticImage` media in `CURRENT_MEDIA`; a shaped overlay kind, so
/// its window box and media box are one (`pin_overlay_chrome`).
fn stand_a_picture() -> Option<MediaData> {
    stand_a_kind(640, 480, MediaType::StaticImage)
}

/// Puts a loading `kind` media at `width`x`height` in `CURRENT_MEDIA` and returns the media it
/// replaced (callers restore it at test end).
fn stand_a_kind(width: u32, height: u32, kind: MediaType) -> Option<MediaData> {
    let previous = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let mut media = create_loading_media(width, height);
    media.media_type = kind;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    previous
}

/// Resets the test-visible globals around a case: pending pinned relaunch, restart count
/// (`RESTART_COUNT`/`LAST_RESTART_REASON`), the standing pin (`stand_pin(None)`), `PIN_ARC`,
/// `VIDEO_PID`, and one queued pin command (a no-op once no pin is up). Does not touch
/// `CURRENT_MEDIA`, `VIDEO_HWND`, `PIN_BOX_REQUEST` or `PIN_PLAYER_GENERATION`.
fn clean_slate() {
    clear_pending_pinned_relaunch();
    clear_restart_count();
    stand_pin(None);
    pin_arc_set(None);
    VIDEO_PID.store(0, Ordering::SeqCst);
    let _ = take_pin_command();
}

/// Takes up `ws-m-frame-truth-first.mkv` at box `(100, 80, 800, 320)` (700x240).
///
/// WHY wide: `src/text/pin_chrome/caption.rs::button_boxes` keeps a right-hand suffix and drops
/// buttons from the left (`Previous`, then `Next`, ...), so a narrower caption could lose the
/// asked button while the window-kept buttons (Minimize/Maximize/Close) remain.
fn take_up_a_video_pin() {
    let first = PathBuf::from("ws-m-frame-truth-first.mkv");
    install(take_up_pinned_window(&first, (100, 80, 800, 320)));
}

/// Swaps the standing pin to `ws-m-frame-truth-second.mkv` (the road a caption Next starts):
/// runs `reconcile_swap_take_up`, puts a 1280x720 loading video in `CURRENT_MEDIA`, and takes
/// the pin up at the box `pin_swap_room` + `pin_update_box(.., (1280, 720), FitToScreen)` gives.
fn step_the_pin_to_another_file() -> PathBuf {
    let (space, bounds, dpi) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let space = pin_swap_space(pin);
            let dpi = pin.dpi;
            Some((space, work_area_at(pin.content.0, pin.content.1), dpi))
        })
        .expect("a pin to swap away from");
    let content = pin_update_box(
        pin_swap_room(space, bounds, dpi),
        (1280, 720),
        PreviewScale::FitToScreen,
    );

    // Both stores hit the single VIDEO_PID slot before any reader: 101 ("outgoing") is
    // overwritten by 102 ("incoming") immediately, so only 102 is observable. Players are
    // published by name rather than begun — a test must not spawn one, and every question here
    // is about the state a swap leaves, not the process it leaves behind.
    VIDEO_PID.store(101, Ordering::SeqCst);
    VIDEO_PID.store(102, Ordering::SeqCst);
    reconcile_swap_take_up();

    let mut video = create_loading_media(1280, 720);
    video.media_type = MediaType::Video;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(video);
    }

    let next = PathBuf::from("ws-m-frame-truth-second.mkv");
    install(take_up_pinned_window(&next, content));
    next
}

/// `PinnedPreview::window_box()` of the standing pin: the box `CapturingWindow` is stood at for
/// press/release/drag roads.
fn the_window_box() -> ScreenRegion {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up")
}

/// First point (scanning y, then x) on the standing pin's caption where `pin_chrome::button_at`
/// returns `kind` and `PinnedPreview::resize_edge` is `None`.
///
/// WHY the edge filter: `pin_input::pinned_press_on` asks the frame edge before the caption, so
/// a point on both begins a resize instead of arming the button. Does not require
/// `pin.chrome.caption`; `pinned_mouse_move` at that point asks the strip back.
fn a_caption_button_point(kind: pin_chrome::CaptionButton) -> (i32, i32) {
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

/// Point `(width / 2, caption + (height - caption) / 2)` in window client px: below the caption
/// band and inside the media. For overlay chrome the media covers the whole window, so the
/// point is still the picture, not a caption button.
fn a_point_in_the_media() -> (i32, i32) {
    let (width, height) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_size()))
        .expect("a pin up");
    let caption = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.caption))
        .unwrap_or(0);

    (width / 2, caption + (height - caption) / 2)
}

/// `PinnedPreview::pressed` of the standing pin: the caption button its press armed, if any.
fn the_pressed_button() -> Option<pin_chrome::CaptionButton> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.pressed))
}

/// Measures the A/B/C dumps and prints what differs; asserts each `toggle_pin_maximized` queues
/// a `PreviewMessage::PinBox`. The invariant itself is asserted in
/// `a_swap_leaves_the_state_a_box_change_leaves`.
#[test]
fn a_dump_of_three_take_ups_is_comparable() {
    let _room = the_room_to_itself();
    let previous_media = stand_a_video(640, 360);
    clean_slate();

    // A: first take-up (first file).
    take_up_a_video_pin();
    let a = pin_state_dump();

    // B: same window shown another file (swap take-up).
    VIDEO_PID.store(101, Ordering::SeqCst);
    step_the_pin_to_another_file();
    let b = pin_state_dump();

    // C: same window after a maximize and a restore (two box changes, nothing else). Each
    // PreviewMessage::PinBox request is asserted then dropped on purpose: the loop's PinBox arm
    // (`src/ui/preview_window/event_loop.rs`) calls `show_pinned_window`, which can begin a film
    // player; a test must not spawn one. Only the half that writes the pin's own state is
    // measured here.
    let mut request = None;
    toggle_pin_maximized(&mut request);
    assert!(
        matches!(request.take(), Some(PreviewMessage::PinBox(_))),
        "a maximize asks for the box it gave the window"
    );
    toggle_pin_maximized(&mut request);
    assert!(
        matches!(request.take(), Some(PreviewMessage::PinBox(_))),
        "and the restore asks for the one it put aside"
    );
    let c = pin_state_dump();

    let ab = difference(&a, &b);
    let bc = difference(&b, &c);

    println!("--- A vs B ---\n{ab:#?}");
    println!("--- B vs C ---\n{bc:#?}");
    println!("--- A (first take-up) ---\n{a:#?}");
    println!(
        "--- repaired by the box change (B vs C but not A vs B) ---\n{:#?}",
        bc.iter()
            .filter(|line| !ab.contains(line))
            .collect::<Vec<_>>()
    );

    stand_pin(None);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// Regression for WS-M: a video pin and its caption Next, the swap to the next file, a
/// title-bar drag, then a picture press and another caption button (steps 1-4) — every step must
/// leave a window that answers the hand.
///
/// GOTCHA: when the pin's remembered geometry and drawn geometry come apart, a title-bar drag
/// moves the window while the caption stays elsewhere and later presses hit the wrong arm;
/// steps 2-4 fail in that state.
#[test]
fn a_video_pin_is_still_usable_after_a_title_bar_drag_that_follows_a_swap() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_a_video(640, 360);
    clean_slate();

    // 1: take up a video pin and press caption Next. A video starts with hidden chrome
    // (`src/ui/preview_window/pin_chrome_layout.rs::PinChrome::hidden`); the move into the
    // caption is what asks the strip back (`pin_input::pinned_mouse_move`).
    take_up_a_video_pin();
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Next);
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, y) };
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a button on a pin that has just come up is a button"
    );
    assert_eq!(
        the_pressed_button(),
        Some(pin_chrome::CaptionButton::Next),
        "so the press armed it"
    );
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and its release is the caption's own"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::NextFile),
        "which walks the listing along"
    );

    // 2: the next file (the swap).
    // `src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts` carries the
    // standing pin's chrome across a same-mode swap, so the caption shown by step 1 stays shown.
    step_the_pin_to_another_file();
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Close);
    // Move before pressing: `pinned_mouse_move` refreshes hover and chrome for this cursor
    // point (a hidden strip is not a hit-test region, and a press on the picture starts a carry
    // instead; see `pin_input::pinned_mouse_move`).
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, y) };
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "and a button on a pin shown another file is still a button"
    );
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "with its own release"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Close),
        "which asks for its own command"
    );

    // 3: drag the title bar. Any caption point that is not a button is a carry handle
    // (`press_carries_the_pin`), modeled here as `begin_pin_drag(.., Move, true)`.
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let caption = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.caption))
        .unwrap_or(0);
    begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);
    assert!(
        pin_is_dragging(),
        "the hand is carrying the window, whatever the swap left behind"
    );
    assert!(
        finish_pin_drag(HWND(0x1000 as *mut _), &window),
        "and letting go of it ends the drag"
    );

    // 4: the window still answers a hand. A press in the picture is the media's own and arms
    // no caption button; a caption button press then arms and releases NextFile as before.
    let (x, y) = a_point_in_the_media();
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a press on the picture is the pin's to act on"
    );
    assert_eq!(
        the_pressed_button(),
        None,
        "and it arms no caption button: the picture is not the caption, whatever the swap left \
         behind (a press at ({x}, {y}) of a window whose caption is {caption} rows tall)"
    );

    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (x, y) = a_caption_button_point(pin_chrome::CaptionButton::Next);
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, y) };
    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "and a caption button is still a caption button"
    );
    assert_eq!(
        the_pressed_button(),
        Some(pin_chrome::CaptionButton::Next),
        "so the press arms it"
    );
    assert!(
        unsafe { pinned_release(HWND(0x1000 as *mut _), x, y, &window) },
        "with its own release"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::NextFile),
        "which asks for its own command rather than another arm's"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// First point on the standing pin's transport bar (mid-height row, scanning x from 0) where
/// `pin_chrome::transport_part_at` names `part`; panics if the bar draws none.
fn a_transport_part_point(part: pin_chrome::TransportPart) -> (i32, i32) {
    let bar = pinned_transport_geometry().expect("a banded pin has a bar");
    let y = bar.top + bar.height / 2;

    (0..bar.width)
        .map(|x| (x, y))
        .find(|(x, y)| pin_chrome::transport_part_at(bar.shape(), *x, *y - bar.top) == Some(part))
        .unwrap_or_else(|| panic!("this bar draws no {part:?} to press"))
}

/// `PinTransport::pressed` of the standing pin: the transport part its press armed, if any.
fn the_pressed_part() -> Option<pin_chrome::TransportPart> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.transport.pressed))
}

/// `UNIT: seconds`; `PinTransport::seeking` of the standing pin: the scrub aim, if any.
fn the_seek_aim() -> Option<f64> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.transport.seeking))
}

/// Writes a real `width`x`height` RGB PNG at `path` so `file_version(path)` hashes a real file;
/// callers pre-seed `hold_box` with the same size so `media_dimensions` answers off-tick.
fn write_a_png_of_size(path: &Path, width: u32, height: u32) {
    image::RgbImage::new(width, height)
        .save(path)
        .expect("a written PNG");
}

/// Regression for WS-M: a swapped pin answers the rest of the bar and the window frame — the
/// Volume popup, Play/pause, the Seek track and the resize edge.
///
/// WHY one test: these are one report. A window whose post-swap geometry is broken usually stops
/// answering caption and bar presses together, and a caption-only fix would pass a caption-only
/// test.
#[test]
fn a_video_pin_is_still_usable_after_a_swap_that_is_followed_by_a_press_on_its_bar() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = stand_a_video(640, 360);
    clean_slate();

    take_up_a_video_pin();
    step_the_pin_to_another_file();

    // Volume: a bar button whose release toggles the popup. A video pin starts with hidden
    // chrome and the swap carries it hidden, so this move is what asks the bar back
    // (`pin_input::pinned_mouse_move` -> `refresh_pin_chrome` -> `pin_chrome_near`); without it
    // `pinned_transport_press` declines on `bar.wanted == false`.
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (x, y) = a_transport_part_point(pin_chrome::TransportPart::Volume);
    unsafe { pinned_mouse_move(HWND(0x1000 as *mut _), x, y) };
    assert!(
        unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
        "a press on the level is the bar's to act on after a swap"
    );
    assert_eq!(
        the_pressed_part(),
        Some(pin_chrome::TransportPart::Volume),
        "so the bar armed it"
    );
    assert!(
        unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and the release is the bar's own"
    );
    assert!(
        pin_volume_open(),
        "so the popup is up, which is what a click on the button does"
    );
    close_pin_volume();

    // Play/pause: the bar is already wanted from the Volume move; press arms
    // `TransportPart::Play`.
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (x, y) = a_transport_part_point(pin_chrome::TransportPart::Play);
    assert!(
        unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
        "and a press on the play/pause is too"
    );
    assert_eq!(
        the_pressed_part(),
        Some(pin_chrome::TransportPart::Play),
        "so the bar armed that one"
    );
    assert!(
        unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) },
        "with its own release"
    );

    // Seek: `pin_seconds_at` needs a duration; set it on the pin's transport instead of waiting
    // for a video probe. The press arms `transport.seeking`; release hands it to
    // `seek_pinned_playback`.
    with_pin(|pin| pin.transport.duration = Some(200.0));
    let bar = pinned_transport_geometry().expect("a banded pin has a bar");
    let (x, y) = (bar.width / 2, bar.top + bar.height / 2);
    assert!(
        unsafe { pinned_transport_press(HWND(0x1000 as *mut _), x, y) },
        "and a press on the track is the bar's own as well"
    );
    assert!(
        the_seek_aim().is_some(),
        "so the scrub has its aim, which is what the release takes the file to"
    );
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    assert!(
        unsafe { pinned_transport_release(HWND(0x1000 as *mut _), x, y, &window) },
        "and its release ends the scrub"
    );

    // Edge: the one drag that ends in a relayout. Stand the `PinDrag` record directly instead
    // of calling `begin_pin_drag`: `pin_drag::finish_pin_drag` reads only `drag.action`
    // (`Resize` writes `PIN_BOX_REQUEST`), releases capture through `window` and drops the drag;
    // `carried` is the not-yet-moved sentinel `apply_pin_drag` expects. ORDER:
    // `take_relayout_request()` below first clears any stale request left by another test.
    take_relayout_request();
    let window = CapturingWindow::around(a_window_at(the_window_box()));
    let (width, height) = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_size()))
        .expect("a pin up");
    let (x, y) = (width - 1, height - 1);
    assert!(
        pin_state().is_some_and(|pinned| {
            pinned
                .pin()
                .is_some_and(|pin| pin.resize_edge(x, y).is_some())
        }),
        "and the corner of the window is on a resize edge"
    );
    // GOTCHA: read the box before `with_pin`
    // (`src/ui/preview_window/pin_chrome_layout.rs::with_pin` holds the PIN_STATE guard while the
    // closure runs). Asking for the window box inside the closure would re-lock `std::sync::Mutex`
    // on the same thread and deadlock.
    let box_ = the_window_box();
    with_pin(move |pin| {
        pin.dragging = Some(PinDrag {
            from: (x, y),
            window: box_,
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
    assert!(pin_is_dragging(), "so the resize is under way");
    assert!(
        finish_pin_drag(HWND(0x1000 as *mut _), &window),
        "and letting go of it ends the resize"
    );
    assert!(
        take_relayout_request().is_some(),
        "which asked for the media at the box the hand settled on"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// Regression oracle: a swap must leave no state a box change would repair — the round trip
/// through `toggle_pin_maximized` is a no-op rather than a repair.
///
/// The A/B/C measurement as an assertion: `difference(&b, &c)` is empty, and `difference(&a, &b)`
/// is exactly the pinned list of fields a swap may change (`pin.content`, `pin.path`,
/// `pin.window_box`, `pin.window_size`, `static.VIDEO_PID`). A field that moves on both a swap
/// and a box change is the defect this suite guards against.
#[test]
fn a_swap_leaves_the_state_a_box_change_leaves() {
    let _room = the_room_to_itself();
    let previous_media = stand_a_video(640, 360);
    clean_slate();

    take_up_a_video_pin();
    let a = pin_state_dump();

    VIDEO_PID.store(101, Ordering::SeqCst);
    step_the_pin_to_another_file();
    let b = pin_state_dump();

    let mut request = None;
    toggle_pin_maximized(&mut request);
    request.take();
    toggle_pin_maximized(&mut request);
    request.take();
    let c = pin_state_dump();

    assert_eq!(
        difference(&b, &c),
        Vec::<String>::new(),
        "a maximize and a restore after a swap change nothing a box change is asked to change"
    );
    // A video pin starts with chrome hidden and the swap carries chrome across same-mode kinds,
    // so A and B hold the same hidden chrome; only the pointer asks a strip back
    // (`src/ui/preview_window/pin_chrome_layout.rs::{PinChrome::hidden, refresh_pin_chrome}`).
    assert_eq!(
        difference(&a, &b),
        vec![
            format!("pin.content: {} | {}", a["pin.content"], b["pin.content"]),
            format!("pin.path: {} | {}", a["pin.path"], b["pin.path"]),
            format!(
                "pin.window_box: {} | {}",
                a["pin.window_box"], b["pin.window_box"]
            ),
            format!(
                "pin.window_size: {} | {}",
                a["pin.window_size"], b["pin.window_size"]
            ),
            format!(
                "static.VIDEO_PID: {} | {}",
                a["static.VIDEO_PID"], b["static.VIDEO_PID"]
            ),
        ],
        "and a swap changes exactly what a swap is: the file, the box that file is laid out in, \
         and the generation that goes with a player being replaced"
    );

    stand_pin(None);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// Regression oracle: the box `pin_update_content` plans for the incoming file is the box
/// `take_up_pinned_window` installs it at.
///
/// WHY it matters: `src/ui/preview_window/pin_install.rs::swap_pinned_media` begins the incoming
/// external player at the planned box before the take-up runs; the take-up clamps the window
/// onto the display (`clamp_pinned_box_within_top`), so an unclamped plan near a display edge
/// splits band and player into two boxes (a transparent band, the player window elsewhere
/// inside the pin's picture, a caption over the film, presses answered by whichever window is
/// under the pointer). A box change has no gap: `toggle_pin_maximized` clamps, writes
/// `pin.content`, then the PinBox relayout starts from that box; `pin_swap::pin_swap_content`
/// is this clamp on the swap side.
///
/// Asked of a picture, not a film: a picture's box needs no video probe, and the road is
/// `pin_update_content` + `take_up_pinned_window` as the loop takes it.
#[test]
fn the_box_a_swap_measures_is_the_box_the_take_up_installs() {
    let _room = the_room_to_itself();
    let previous_media = stand_a_picture();
    clean_slate();

    let folder = std::env::temp_dir().join("rhp-ws-m-frame-truth");
    let _ = std::fs::create_dir_all(&folder);
    let first = folder.join("ws-m-frame-truth-first.png");
    let next = folder.join("ws-m-frame-truth-next.png");
    write_a_png_of_size(&first, 700, 300);
    write_a_png_of_size(&next, 700, 700);
    // Pre-seed MEASURED_BOXES with each file's `MeasureScope::File` box: this is what the
    // off-thread measure behind `picture_box` -> `measured_off_the_tick` stores, so
    // `pin_update_content` answers synchronously instead of `PinBox::Waiting`.
    for (path, size) in [(&first, (700, 300)), (&next, (700, 700))] {
        hold_box(path, &file_version(path), &MeasureScope::File, Some(size));
    }

    // The display this runs on, and a pin standing at its top edge — where a taller next file
    // centred on the box overhangs the work-area top and `clamp_pinned_box_within_top` pulls it
    // back down. A pin mid-display never hits this: a swap walk looks right until a file is
    // taller than the last.
    let display = work_area_at(40, 40);
    let left = display.left + 40;
    let top = display.top;
    install(take_up_pinned_window(
        &first,
        (left, top, left + 700, top + 300),
    ));

    let (space, bounds, dpi) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let space = pin_swap_space(pin);
            let dpi = pin.dpi;
            Some((space, work_area_at(pin.content.0, pin.content.1), dpi))
        })
        .expect("a pin to swap away from");

    let Some(PinBox::Measured(planned)) =
        pin_update_content(space, &next, bounds, dpi, TEST_SCREEN_HEIGHT)
    else {
        panic!("a picture of a shape of its own is measured, not waited for");
    };
    let installed = take_up_pinned_window(&next, planned);

    assert_eq!(
        planned, installed.content,
        "the box a swap measures its file out in is the box the take-up installs it in: the swap \
         begins the incoming player in the first one, before the take-up has run"
    );

    let _ = std::fs::remove_file(&first);
    let _ = std::fs::remove_file(&next);
    stand_pin(None);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// Walk through a sound's card while the window is maximized: `pin_update_content` lays an audio
/// card out at its own measured size centred on the standing box, never fitted to the pin's
/// bound or the maximized room.
///
/// A sound card has no maximized frame (`PinFrame::None`, so its caption draws no maximize) yet
/// `take_up_pinned_window_with_facts` carries the pin's `restore` onto the card; the file after
/// the card therefore takes `pin_update_content`'s `space.maximized` arm and is fitted to
/// `space.room` at `FitToScreen`, not to the bound the picture before the card set.
#[test]
fn a_maximize_a_card_steps_over_is_kept_for_the_file_after_the_card() {
    let _room = the_room_to_itself();
    let previous_media = stand_a_picture();
    clean_slate();

    let folder = std::env::temp_dir().join("rhp-ws-m-card-maximize");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // The display this runs on: the room a maximized window's file is laid out against.
    let display = work_area_at(40, 40);
    let bounds = ScreenBounds {
        left: display.left,
        top: display.top,
        right: display.right,
        bottom: display.bottom,
    };

    // The picture the pin is taken up on, at a box matching its 700x300 shape; the take-up sets
    // `pin.bound` to its longest side (700), the ceiling later files are fitted into.
    let first = folder.join("ws-m-card-maximize-first.png");
    let next = folder.join("ws-m-card-maximize-next.png");
    write_a_png_of_size(&first, 700, 300);
    write_a_png_of_size(&next, 4000, 3000);
    // Pre-seed the two pictures' `MeasureScope::File` boxes (the cache `picture_box` ->
    // `measured_off_the_tick` fills) so the swap lays out the answer, not the wait.
    for (path, size) in [(&first, (700, 300)), (&next, (4000, 3000))] {
        hold_box(path, &file_version(path), &MeasureScope::File, Some(size));
    }
    let left = bounds.left + 40;
    let top = bounds.top;
    stand_a_kind(700, 300, MediaType::StaticImage);
    install(take_up_pinned_window(
        &first,
        (left, top, left + 700, top + 300),
    ));

    // Maximize: the box fits the room (`pinned_media_box` at `FitToScreen`) and the box it had
    // goes into `pin.restore` for the restore to put back.
    let mut request = None;
    toggle_pin_maximized(&mut request);
    assert!(
        matches!(request.take(), Some(PreviewMessage::PinBox(_))),
        "a maximize asks for the box it gave the window"
    );
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.restore))
            .expect("a pin up")
            .is_some(),
        "a maximized window has a box to restore to"
    );

    // The sound the walk steps onto: `audio_track::remember` answers its track probe, and
    // `hold_box` holds the card box under the `MeasureScope::Room` key `audio_box` looks up
    // (`audio_box_room(bounds, current_audio_scale(), 96)`). GOTCHA: dpi 96 must match the pin's
    // `dpi` from the test display or the held box misses and the swap returns `PinBox::Waiting`.
    let song = folder.join("ws-m-card-maximize-song.mp3");
    std::fs::write(&song, b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00")
        .expect("a written file");
    audio_track::remember(
        &song,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("MP3".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(192_000),
            duration: Some(180.0),
        },
    );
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
    hold_box(&song, &file_version(&song), &scope, Some((240, 200)));

    // Step onto the card: the measured audio box (240x200) is centred on the standing box
    // (`pin_swap_centre`); the `space.maximized` arm is not consulted for audio.
    let (space, bounds_at, dpi) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let space = pin_swap_space(pin);
            let dpi = pin.dpi;
            Some((space, work_area_at(pin.content.0, pin.content.1), dpi))
        })
        .expect("a pin to swap away from");
    let Some(PinBox::Measured(card)) =
        pin_update_content(space, &song, bounds_at, dpi, TEST_SCREEN_HEIGHT)
    else {
        panic!("a measured card is its own size, not a wait")
    };
    assert_eq!(
        (card.2 - card.0, card.3 - card.1),
        (240, 200),
        "a card is laid out at its own size even where the window is maximized"
    );

    // Take up the card: `take_up_pinned_window_with_facts` re-measures the pinned card
    // (`pinned_audio_card_box`) and carries `restore` from the standing pin, so the window
    // stays maximized across a kind whose `PinFrame::None` has no maximize.
    stand_a_kind(240, 200, MediaType::Audio);
    install(take_up_pinned_window(&song, card));
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.restore))
            .expect("a pin up")
            .is_some(),
        "a card is shown no maximize to stay in, but the window's own maximize is not \
         given up by the step onto it"
    );
    let card_window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    assert!(
        (card_window.2 - card_window.0) * 2 < bounds.right - bounds.left,
        "the card on screen is its own size, where the box a maximized window fills is \
         the room's"
    );

    // Step off the card onto the next picture: the pin still has `restore` (`space.maximized`),
    // so `pin_update_content` fits it to `space.room` at `FitToScreen`, not to the pin's bound
    // (the 700 square the first picture set).
    let (space, bounds_at, dpi) = pin_state()
        .and_then(|pinned| {
            let pin = pinned.pin()?;
            let space = pin_swap_space(pin);
            let dpi = pin.dpi;
            Some((space, work_area_at(pin.content.0, pin.content.1), dpi))
        })
        .expect("a pin to swap away from");
    let Some(PinBox::Measured(planned)) =
        pin_update_content(space, &next, bounds_at, dpi, TEST_SCREEN_HEIGHT)
    else {
        panic!("a picture of a shape of its own is measured, not waited for")
    };
    assert_ne!(
        space.room.region(),
        pin_swap_room(space, bounds, dpi),
        "the bound the picture before the card left is a ceiling the room is not"
    );
    assert_eq!(
        planned,
        pin_update_box(space.room.region(), (4000, 3000), PreviewScale::FitToScreen),
        "the file after the card is fitted to the room the display has, as the window \
         it follows was maximized"
    );

    // Taking up that picture carries `restore` again: the window remains maximized with the box
    // it had before the card.
    stand_a_kind(4000, 3000, MediaType::StaticImage);
    install(take_up_pinned_window(&next, planned));
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.restore))
            .expect("a pin up")
            .is_some(),
        "a picture shown after a card is shown the maximized window the card stepped \
         over"
    );

    let _ = std::fs::remove_dir_all(&folder);
    stand_pin(None);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// Regression for WS-M: a walk step that lands while the pin is a bubble takes the next file up
/// with `collapsed` carried true (`take_up_pinned_window_with_facts` reads `pin_is_collapsed`)
/// and writes the reached file into `pin.path`.
///
/// The real road is the end-of-file `Continue` walk (`pin_mode_video_end_of_file` ==
/// `PinEndOfFile::Continue` -> `pin_walk::ask_pin_walk`). A collapse must not let the take-up
/// raise the window beside the bubble; `show_pinned_window` early-returns for a collapsed pin, so
/// the restore brings up the file the bubble stands for only if the take-up wrote it there.
#[test]
fn a_walk_while_the_pin_is_a_bubble_leaves_the_window_a_bubble_on_the_next_file() {
    let _room = the_room_to_itself();
    let previous_media = stand_a_video(640, 360);
    clean_slate();

    take_up_a_video_pin();

    // Stand the collapse state directly (`pin_bubble::collapse_pin_to_at` sets
    // `pin.collapsed = true` under PIN_STATE) without its real-window hide and bubble road.
    with_pin(|pin| pin.collapsed = true);

    // The walk's swap: take the next file up with the box the collapsed pin keeps; publish the
    // player pid by name rather than spawn one (as `step_the_pin_to_another_file` does), and
    // begin nothing for the file the bubble is not showing.
    let box_ = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    VIDEO_PID.store(102, Ordering::SeqCst);
    let next = PathBuf::from("ws-m-frame-truth-second.mkv");
    install(take_up_pinned_window(&next, box_));

    let dump = pin_state_dump();
    assert_eq!(
        dump.get("pin.collapsed").map(String::as_str),
        Some("true"),
        "a file a walk lands on is swapped in behind the bubble rather than shown: the window is \
         off the screen, and a take-up that put it up is the double window the bubble refuses"
    );
    assert_eq!(
        dump.get("pin.path"),
        Some(&format!("{next:?}")),
        "and what the bubble stands for is the file the walk reached, so the restore brings up the \
         next file rather than the one the walk left"
    );

    stand_pin(None);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}
