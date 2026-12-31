use super::*;

/// `pin_keyboard_wanted_back(claimed, has_focus)` is `claimed && !has_focus`: true only while the
/// pin holds its own record of a claimed keyboard (`pin_window::pin_claims_the_keyboard`) and
/// Windows' live answer (`GetFocus() == pinned_window`, `pin_model::pin_is_focused`) is false.
///
/// WHY: the claim is written on `pin_take_focus`'s answer (`take_keyboard`). A player relaunch (every
/// navigation, seek and resize) or a briefly activatable ffplay window can take focus between ticks
/// — the player window is created without `WS_EX_NOACTIVATE` and styled only by this app's monitor
/// thread (`ffplay_window.rs::apply_noactivate_to_hwnd`) — and all four of FFmpeg's arrows are seek
/// keys (fixed increments, `video_launch::rewind_launch_seconds`), so an arrow reaching the player is
/// a seek.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pin_keyboard_wanted_back`.
#[test]
fn a_pin_that_claims_the_keyboard_and_does_not_have_it_asks_for_it_back() {
    assert!(
        pin_keyboard_wanted_back(true, false),
        "a claim standing while Windows says the pin does not have the caret is a claim that \
             has stopped being true, and the pin's arrows are then the keys of whatever is in front \
             of it"
    );
    assert!(
        !pin_keyboard_wanted_back(false, false),
        "a pin that was never given the keyboard must not ask for it: that is asking for a \
             keyboard nobody handed over, and the claim would be written on the asking"
    );
    assert!(
        !pin_keyboard_wanted_back(true, true),
        "a pin that still has the caret holds the keyboard it claimed, and asking again is the \
             ask that takes the focus from whatever the user is now working in"
    );
}

/// The pin's own key table maps the four arrows to app commands, never to a seek: Left/Right ->
/// `Previous`/`Next`, Up/Down -> `CaretUp`/`CaretDown`.
///
/// The full mapping is asserted in
/// `src/ui/preview_window/tests/pin_keys.rs::a_key_reaches_a_pin_by_being_the_one_the_keyboard_is_in`.
/// The app never posts a seek key to a player — the only key it posts is the pause key
/// (`ffplay_window::video_key_pause`, `VIDEO_PAUSE_KEY` / `video_launch::MPV_PAUSE_BINDING`) — so an
/// arrow that reaches ffplay's window is the player seeking itself, a statement about *which window*
/// got the key (see `a_pin_that_claims_the_keyboard_and_does_not_have_it_asks_for_it_back`), not
/// about what the pin's key means. That is also why a loop is begun again at 0 rather than by posting
/// an arrow (`video_launch::rewind_launch_seconds`).
///
/// `CaretUp`/`CaretDown` are the page caret when a focused text page takes them, else the playlist
/// pick/row or the folder walk — decided where the file in the window is known, not here (see
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
#[test]
fn an_arrow_on_a_pinned_window_is_never_a_seek() {
    for (vk, expected, name) in [
        (VK_LEFT.0 as i32, PinCommand::Previous, "left"),
        (VK_RIGHT.0 as i32, PinCommand::Next, "right"),
    ] {
        assert_eq!(
            pinned_key_command(vk),
            Some(expected),
            "{name} walks the pin's own folder, in both the pin's directions and not only in \
                 the reading one"
        );
    }

    for (vk, expected, name) in [
        (VK_UP.0 as i32, PinCommand::CaretUp, "up"),
        (VK_DOWN.0 as i32, PinCommand::CaretDown, "down"),
    ] {
        assert_eq!(
            pinned_key_command(vk),
            Some(expected),
            "{name} is the page's caret, which is a walk of the folder to a pin that holds no page"
        );
    }
}

/// The hook table (`crate::app::seam::PIN_KEY_COMMANDS`, decoded by `window_proc::hook_pin_key_command`)
/// and the pin window's table (`window_proc::pinned_key_command`) name the same keys with the same
/// `PinCommand`s.
///
/// WHY two tables: a `WH_KEYBOARD_LL` callback may not take the pin lock, so the hook reads only the
/// seam's fixed table (`src/shell/key_input.rs::key_hook_proc`). A key the pin window answers and
/// the hook does not name reaches FFmpeg's player whenever the caret is in its window — and every
/// FFmpeg seek key is a fixed increment (`video_launch::rewind_launch_seconds`), so an arrow there is
/// a step, not a walk. A key the hook names and the pin window does not answer is acted on for a
/// caret the window never had. Either way the key is answered by the wrong party, or by both.
///
/// The message class is the same rule: `pin_key_message_acts` is plain `WM_KEYDOWN` only (the pin
/// window handles `WM_KEYDOWN | WM_SYSKEYDOWN` but answers only a plain keydown, swallowing
/// `Alt+F4`/`Alt+Tab`; `crate::app::seam::pin_key_message_acts`), and `pinned_key_message_command`
/// asks it, so a hook that counted `WM_SYSKEYDOWN` would answer system chords (`Alt`+Left,
/// `Alt`+Space) the window threw away.
#[test]
fn the_hook_and_the_pin_window_answer_the_same_keys_the_same_way() {
    use crate::app::seam::{pin_key_command, pin_key_message_acts, PIN_KEY_COMMANDS};

    for (vk, command) in PIN_KEY_COMMANDS {
        assert_eq!(
            hook_pin_key_command(command),
            pinned_key_command(vk),
            "the hook counts `{vk:#x}` as command {command}, and that number has to mean what \
                 the pin's own window would have done with the key, or a walk arrives as a close"
        );
    }

    // Both directions over every vk a `wParam` can hold: a key only one side answers is answered by
    // the wrong party (or by both) when the caret is in the pin's player window.
    let drifted: Vec<i32> = (0..=0xFF)
        .filter(|vk| pinned_key_command(*vk).is_some() != pin_key_command(*vk).is_some())
        .collect();

    assert!(
        drifted.is_empty(),
        "these keys are answered by one of the two mappings and not the other, which is a key \
             acted on once for a caret this app is not in and passed on once for a caret it is: \
             {drifted:#x?}"
    );

    // Message class over the four key messages: `pin_key_message_acts` (asked by the hook's
    // `the_pin_answers_key` and by `pinned_key_message_command`) must agree with the pin window's own
    // procedure (`pinned_key_message_command` -> `pin_key_message_acts`) on every one.
    for (message, acted_on, name) in [
        (WM_KEYDOWN, true, "a key-down"),
        (WM_SYSKEYDOWN, false, "a system key-down"),
        (WM_KEYUP, false, "a key release"),
        (
            windows::Win32::UI::WindowsAndMessaging::WM_SYSKEYUP,
            false,
            "a system release",
        ),
    ] {
        assert_eq!(
            pin_key_message_acts(message),
            acted_on,
            "{name} of a key a standing pin answers is {acted_on} answered by the hook, and a \
                 chord the pin's own window throws away must not be counted for a caret this app is \
                 in merely because the caret is in FFmpeg's window instead"
        );
        assert_eq!(
            pinned_key_message_command(message, VK_LEFT.0 as i32, 0, false).is_some(),
            acted_on,
            "and {name} is answered by the pin's own window on the same question, or the same \
                 key is a walk for one of the two windows this app has and nothing for the other"
        );
    }
}

/// A `Win` chord asks the pin nothing, whatever the pin's own key table would have made of the key:
/// `pinned_key_message_command` gates Win+arrow chords (`a_win_chord_takes`, the four arrows only) to
/// `None` for both keydown classes. The hook owns the chords while the caret is in one of the pin's
/// windows (`src/shell/key_input.rs::key_hook_proc`): Win+Down = `Minimize`, Win+Shift+Left/Right =
/// `MoveToDisplay`, other Win+arrows swallowed uncounted (`PinWinChord`).
///
/// WHY: without the gate the window's table would read Win+Down as `CaretDown` and Win+Up as
/// `CaretUp` (folder walk / playlist step) and Win+Left/Right as `Previous`/`Next` — a file stepped
/// on for a key that was a Shell window arrangement (`pin_geometry::pin_command_request`).
/// GOTCHA: only the four arrows are chords (`pin_win_chord`); every other table key still maps under
/// Win here, e.g. Win+Space -> `TogglePlayback` (the Shell itself treats Win+Space as the keyboard
/// layout shortcut; the pin window does not see it in practice).
#[test]
fn a_win_chord_asks_the_pin_nothing_and_is_not_the_key_table() {
    for (vk, name) in [
        (VK_LEFT.0 as i32, "left"),
        (VK_RIGHT.0 as i32, "right"),
        (VK_UP.0 as i32, "up"),
        (VK_DOWN.0 as i32, "down"),
    ] {
        for message in [WM_KEYDOWN, WM_SYSKEYDOWN] {
            assert_eq!(
                pinned_key_message_command(message, vk, 0, true),
                None,
                "the {name} arrow under a held Win key is the Shell's, and nothing is asked of \
                 the pin for it"
            );
        }

        // Same key without Win is the pin's: the gate is the chord, not the arrow.
        assert!(
            pinned_key_message_command(WM_KEYDOWN, vk, 0, false).is_some(),
            "the {name} arrow is the pin's own key whenever no Win key is held"
        );
    }

    // `hook_pin_win_chord` covers every index `PIN_WIN_CHORD_COUNT` reserves (0 minimize, 1/2 move
    // left/right) and no other: a counted index with no arm would be a chord swallowed for nothing.
    for chord in 0..crate::app::seam::PIN_WIN_CHORD_COUNT as u8 {
        assert!(
            hook_pin_win_chord(chord).is_some(),
            "chord {chord} is one the loop has something to do with"
        );
    }
    assert_eq!(
        hook_pin_win_chord(crate::app::seam::PIN_WIN_CHORD_COUNT as u8),
        None,
        "and a number past them is nothing"
    );

    // Not an arrow -> not a chord (`a_win_chord_takes`): the table key still maps with Win held.
    // `Win`+Space is the Shell's keyboard-layout shortcut, but this window's mapping
    // (`pinned_key_message_command`) answers `Space` as `TogglePlayback` when asked.
    assert_eq!(
        pinned_key_message_command(WM_KEYDOWN, VK_SPACE.0 as i32, 0, true),
        Some(PinCommand::TogglePlayback),
        "a Space under `Win` is the pin's hold, as it always was"
    );
}

/// Test `PinWindow` adapter whose `release_capture` delivers the machine's synchronous re-entrancy:
/// `ReleaseCapture` sends `WM_CAPTURECHANGED` to the losing window on the same thread, during the
/// call, where `window_proc::window_proc` calls `pin_drag::pin_capture_lost` — still inside the
/// release that caused it. A recorder that only recorded the release would miss the re-entrant settle
/// that clears every captured gesture (caption press, seek, knob drag).
///
/// WHY shared: it is the machine stand-in, not one road's — used by
/// `src/ui/preview_window/tests/pin_cards.rs`,
/// `src/ui/preview_window/tests/text_page_presses.rs`,
/// `src/ui/preview_window/tests/ws_k_chrome_nav.rs` and
/// `src/ui/preview_window/tests/ws_m_frame_truth.rs`.
pub(super) struct CapturingWindow {
    inner: RecordedPinWindow,
}

impl CapturingWindow {
    /// Wrap `inner`, forwarding every `PinWindow` call except `release_capture`, which also calls
    /// `pin_capture_lost(self)` after `inner` releases.
    pub(super) fn around(inner: RecordedPinWindow) -> Self {
        Self { inner }
    }
}

impl PinWindow for CapturingWindow {
    fn hwnd(&self) -> isize {
        self.inner.hwnd()
    }

    fn foreground(&self) -> isize {
        self.inner.foreground()
    }

    fn pointer(&self) -> Option<(i32, i32)> {
        self.inner.pointer()
    }

    fn window_box(&self, hwnd: isize) -> Option<ScreenRegion> {
        self.inner.window_box(hwnd)
    }

    fn capture(&self, hwnd: isize) {
        self.inner.capture(hwnd)
    }

    fn release_capture(&self, hwnd: isize) {
        self.inner.release_capture(hwnd);
        // Machine behaviour: `ReleaseCapture` sends `WM_CAPTURECHANGED` back into this thread's
        // window procedure synchronously, still inside the release call, where `pin_capture_lost`
        // runs (`window_proc::window_proc`).
        pin_capture_lost(self);
    }

    fn set_focusable(&self, hwnd: isize, focusable: bool) {
        self.inner.set_focusable(hwnd, focusable)
    }

    fn set_focus(&self, hwnd: isize) {
        self.inner.set_focus(hwnd)
    }

    fn set_foreground(&self, hwnd: isize) {
        self.inner.set_foreground(hwnd)
    }

    fn hide_pin_windows(&self) {
        self.inner.hide_pin_windows()
    }

    fn hide_pin_bubble(&self) {
        self.inner.hide_pin_bubble()
    }

    fn show_pin_bubble(&self, anchor: ScreenRegion) {
        self.inner.show_pin_bubble(anchor)
    }

    fn destroy_pin_bubble(&self) {
        self.inner.destroy_pin_bubble()
    }

    fn install_pin_surface(&self, box_: ScreenRegion) {
        self.inner.install_pin_surface(box_)
    }

    fn repaint(&self) {
        self.inner.repaint()
    }

    fn post(&self, hwnd: isize, message: u32) {
        self.inner.post(hwnd, message)
    }
}

/// Take (not read) the relayout box a finished resize wrote to `PIN_BOX_REQUEST`
/// (`pin_drag::finish_pin_drag` -> loop `relayout_pinned_media`).
///
/// WHY take: `PIN_BOX_REQUEST` is a process-global slot the loop drains on its next turn and other
/// tests write it too; a leftover box would lay out whatever pin ran next.
/// XREF: used by `src/ui/preview_window/tests/ws_l_take_up.rs` and
/// `src/ui/preview_window/tests/ws_m_frame_truth.rs`.
pub(super) fn take_relayout_request() -> Option<ScreenRegion> {
    PIN_BOX_REQUEST
        .lock()
        .ok()
        .and_then(|mut request| request.take())
}

/// A double press is `within_double_click`: `now - then <= GetDoubleClickTime()` and
/// `|point - at| <= SM_CXDOUBLECLK/2` / `SM_CYDOUBLECLK/2` per axis, both read live from the mouse
/// settings. Neither measure alone makes a pair: a press outside the time or the wander box is the
/// first press of a new pair (it overwrites `PinnedPreview::last_press`).
/// XREF: `src/ui/preview_window/pin_input.rs::{within_double_click, pin_double_click_press}`.
#[test]
fn two_presses_are_one_double_click_only_inside_the_machines_own_measures() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    stand_pin(Some(overlay_pin((100, 100, 500, 400), PinChrome::always())));

    let (x, y) = (200, 200);

    // No `last_press` yet: the first press is nobody's second.
    assert!(
        !pin_double_click_press(x, y),
        "the first press of a window is nobody's second"
    );
    assert!(
        pin_double_click_press(x, y),
        "and the press after it, at the same place, is the second of the two"
    );

    // The pointer-wander box is read live (`SM_CXDOUBLECLK`/`SM_CYDOUBLECLK` / 2): one pixel past
    // `reach` starts a new pair and overwrites `last_press`, so the next press pairs with that one.
    let (reach_x, reach_y) = unsafe {
        (
            GetSystemMetrics(SM_CXDOUBLECLK) / 2,
            GetSystemMetrics(SM_CYDOUBLECLK) / 2,
        )
    };
    let far = (x + reach_x + 1, y);
    assert!(
        !pin_double_click_press(far.0, far.1),
        "a press outside the box the pointer may wander in is not a double-click of the one before \
         it"
    );
    assert!(
        pin_double_click_press(far.0, far.1 + reach_y),
        "and a press inside that box of the press before it is one"
    );

    // The time bound is read live too and asked directly of `within_double_click` (a test cannot
    // wait a double-click out): `GetDoubleClickTime()` ms is inside, +1 ms is out.
    let now = Instant::now();
    let read = u64::from(unsafe { GetDoubleClickTime() });
    assert!(
        within_double_click(now, (x, y), now + Duration::from_millis(read), (x, y)),
        "a press inside the time Windows reads a double-click in is part of one"
    );
    assert!(
        !within_double_click(now, (x, y), now + Duration::from_millis(read + 1), (x, y)),
        "and one after that time is a press of its own"
    );

    stand_pin(previous_pin);
}

/// The second press of a double-click pair (`pin_double_click_center` on, reset off) centres the pin
/// (`centre_pinned_window`) instead of beginning a drag — a window moved under a press still holding
/// the pointer would be carried back by the next move (`press_carries_the_pin`).
///
/// Size reset is off here (`DoubleClickSettings::stood_at(true, false)`), so only the move is asked;
/// the reset-on case is the next test.
/// XREF: `src/ui/preview_window/pin_input.rs::press_carries_the_pin`.
#[test]
fn a_paired_press_on_a_pinned_window_puts_it_in_the_middle_of_its_screen() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let _settings = DoubleClickSettings::stood_at(true, false);

    // Picture in the display's corner and a `StaticImage` in `CURRENT_MEDIA`, so
    // `pinned_content_is_the_pins()` is true (a text page would keep the press).
    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 400, room.top + 300);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(400, 300);
        media.media_type = MediaType::StaticImage;
        *current = Some(media);
    }

    // Below the caption band and clear of `pin_resize_edge`'s border, so the press reaches the
    // content arm rather than a caption button or a resize.
    let (x, y) = (100, pinned_caption_height(96, None) + 100);
    let hwnd = HWND(0x1000 as *mut _);
    let content_now = || pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content));

    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "a press on the picture is the window's to act on"
    );
    assert_eq!(
        content_now(),
        Some(content),
        "the first press of a pair moves the window nowhere: what it begins is a drag, and a drag \
         that has not been carried is not a move"
    );

    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "and the second press of the pair is the window's to act on as well"
    );
    let moved = content_now().expect("the pin this test put up");
    assert_ne!(
        moved, content,
        "the pair moved nothing: a double-click asks for the window to be put in the middle of the \
         screen it stands on"
    );
    assert_eq!(
        (moved.2 - moved.0, moved.3 - moved.1),
        (content.2 - content.0, content.3 - content.1),
        "and it is a move and nothing else — the size is the one the window had"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// A model band's press belongs to the scene (`f3d_player::press_the_models_band`), asked after every
/// chrome arm in `pinned_press_on`: a caption button arms itself, a frame corner begins a resize,
/// transport Play arms `TransportPart::Play`, and a press on the picture is swallowed with no drag (a
/// scene is not a handle). Chrome rows are drawn in the pin's window (the model window's client is
/// entirely picture, `f3d_player::answer_a_models_band`), so asking the scene first would leave a
/// model box with no handle.
#[test]
fn a_models_band_leaves_the_chrome_and_the_frame_to_the_pin() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    // No published window and no thumbnail source, so `f3d_player::the_models_window()` is `None` and
    // nothing is posted; the test asks only which of the pin's arms claims each press.
    let previous_hwnd = VIDEO_HWND.swap(0, Ordering::SeqCst);
    pin_film_thumbnail::forget_the_thumbnail();

    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 400, room.top + 300);
    let caption = pinned_caption_height(96, None);
    let mut pin = overlay_pin(content, PinChrome::always());
    // Fixture: a transport bar (`transport_bar`, `transport_live`) on a pin whose media is a model, so
    // both chrome and the model band exist to press (`pinned_transport_geometry`).
    pin.transport_bar = true;
    pin.transport_live = true;
    stand_pin(Some(pin));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(400, 300);
        media.media_type = MediaType::Model;
        *current = Some(media);
    }

    let hwnd = HWND(0x1000 as *mut _);
    let dragged = || pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging));

    // Picture area: `press_the_models_band` claims the press (true even with no source window) and no
    // drag starts.
    assert!(
        unsafe { pinned_press(hwnd, 100, caption + 100) },
        "a press on the picture is answered rather than falling through to the window under it"
    );
    assert!(
        dragged().is_none(),
        "and a scene is not a box a hand carries"
    );

    // Caption button (`pin_chrome::button_boxes`, close is last): arms `pin.pressed`.
    let (close, close_x) = pin_chrome::button_boxes(400, caption, 96, true, false)
        .last()
        .map(|button| (button.kind, (button.rect.left + button.rect.right) / 2))
        .expect("a caption this wide carries its buttons");
    assert!(
        unsafe { pinned_press(hwnd, close_x, caption / 2) },
        "a caption's button is the pin's"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.pressed)),
        Some(close),
        "and it arms itself rather than turning the model under it"
    );

    // Frame corner: the edge arm (`pin_resize_edge`) runs before popups, caption, transport and the
    // models band, so `(2, 2)` begins a resize.
    let window = RecordedPinWindow::with(
        hwnd.0 as isize,
        Some((content.0 + 2, content.1 + 2)),
        Some(content),
    );
    assert!(
        unsafe { press_the_pin(hwnd, 2, 2, &window, true) },
        "the frame is the pin's"
    );
    assert!(
        matches!(
            dragged().map(|drag| drag.action),
            Some(PinDragAction::Resize(edge)) if edge.left && edge.top
        ),
        "and a corner begins a resize rather than turning the model under it"
    );

    // Transport Play part: the bar arm (`pinned_transport_press`) runs before the models band.
    let bar = pinned_transport_geometry().expect("a bar standing on this pin");
    let (play_x, play_y) = (0..bar.width)
        .map(|x| (x, bar.top + bar.height / 2))
        .find(|(x, y)| {
            pin_chrome::transport_part_at(bar.shape(), *x, *y - bar.top)
                == Some(pin_chrome::TransportPart::Play)
        })
        .expect("a live bar draws a play button");
    assert!(
        unsafe { pinned_press(hwnd, play_x, play_y) },
        "the bar over a model's band is the pin's"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.transport.pressed)),
        Some(pin_chrome::TransportPart::Play),
        "and it arms the bar's own button"
    );

    // Cleanup: `MODEL_DRAG` is process-global; `settle_a_models_drag` ends a turn left latched by
    // another test (a press whose release went to f3d).
    f3d_player::settle_a_models_drag();

    VIDEO_HWND.store(previous_hwnd, Ordering::SeqCst);
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// With `pin_double_click_reset_size` on (`DoubleClickSettings::stood_at(true, true)`), the pair asks
/// the loop for the size (`ask_pin(PinCommand::ResetSize)`) instead of writing a box: a size is what
/// the media is laid out at, so `reset_pinned_size` decides the box on the loop; the press leaves
/// `pin.content` unchanged.
/// XREF: `src/ui/preview_window/pin_geometry.rs::reset_pinned_size`.
#[test]
fn a_paired_press_asks_for_the_size_back_rather_than_writing_one() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let _settings = DoubleClickSettings::stood_at(true, true);

    // Same fixture as the centring test: corner picture, `StaticImage`, point in the content band.
    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 400, room.top + 300);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(400, 300);
        media.media_type = MediaType::StaticImage;
        *current = Some(media);
    }

    let (x, y) = (100, pinned_caption_height(96, None) + 100);
    let hwnd = HWND(0x1000 as *mut _);
    let content_now = || pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content));

    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "a press on the picture is the window's to act on"
    );
    assert!(
        take_pin_command().is_none(),
        "the first press of a pair asks the loop for nothing"
    );

    assert!(
        unsafe { pinned_press(hwnd, x, y) },
        "and the second press of the pair is the window's to act on as well"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::ResetSize),
        "a pair with the size reset on did not ask the loop for the window's size back"
    );
    assert_eq!(
        content_now(),
        Some(content),
        "and the press wrote a box of its own: what a pair asks for is a size, and a size is a \
         thing the loop lays the file out at"
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// `begin_pin_pan` takes the press for a pan only when `PinZoom::picture_box(size)` differs from the
/// whole client box, i.e. the drawn picture overhangs its window (`fills` false: drawn > window + 1 px
/// per axis); a picture that fits stays the window's handle. Both halves are the same press, differing
/// only by the wheel zoom between them.
#[test]
fn a_press_on_a_picture_bigger_than_its_window_carries_the_picture_rather_than_the_window() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let hwnd = HWND(0x1000 as *mut _);
    let window = a_window_at(content);
    let dragging = || pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging));

    // `for_test`'s `PinZoom::filling` leaves drawn (100x100) inside the 400x300 window (`fills`
    // true): `begin_pin_pan` declines and no drag is taken.
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    assert!(
        !begin_pin_pan(hwnd, &window),
        "a picture the size of its window is not a picture with room to be carried"
    );
    assert!(dragging().is_none(), "and nothing is taken hold of for one");

    // Same pin with `with_pin_zoom(.., 3.0)`: drawn 1200x900 overhangs the 400x300 window.
    stand_pin(Some(with_pin_zoom(
        overlay_pin(content, PinChrome::always()),
        3.0,
    )));
    assert!(
        begin_pin_pan(hwnd, &window),
        "a picture drawn larger than its window is the hand's own handle"
    );
    assert!(
        matches!(
            dragging().map(|drag| drag.action),
            Some(PinDragAction::Pan { from }) if from == (0.0, 0.0)
        ),
        "a press begins a pan of it, measured from the pan the pin already had"
    );
    assert!(
        window.calls().contains(&PinWindowCall::Capture),
        "and the pointer is taken for the duration of the drag"
    );

    // A move carries `PinZoom::pan` by the pointer delta and leaves `pin.content` (the window box)
    // alone: the pan is a place, `zoom.drawn` stays 1200x900.
    super::probes::step_the_pin_drag_by(40, 25);
    unsafe { apply_pin_drag(hwnd) };

    let zoom = pin_state()
        .and_then(|pinned| pinned.pin().and_then(|pin| pin.zoom))
        .expect("the pin this test stood up");
    assert!(
        (zoom.pan.0 - 40.0).abs() <= 2.0 && (zoom.pan.1 - 25.0).abs() <= 2.0,
        "the picture went the way the hand did and by as much: {:?}",
        zoom.pan
    );
    assert_eq!(
        zoom.drawn,
        {
            let (width, height) = region_size(content);
            (width as f32 * 3.0, height as f32 * 3.0)
        },
        "and a pan is a place rather than a size: the picture is drawn exactly as large as it was"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content)),
        Some(content),
        "and the window the press was on is not the drag's to move"
    );

    stand_pin(None);
    stand_pin(previous_pin);
}

/// A pan does not paint per pointer report: `apply_pin_drag` writes `PinZoom::pan` and sets
/// `A_PAN_OWES_A_REPAINT` (`a_pan_owes_a_repaint`); the loop paints on its tick, paced by
/// `wait_for_the_compositor` while `pin_is_panning()`.
///
/// WHY: a pan paint composes the whole band through the sampler (`resample_into_band`; ~2.3 ms
/// measured for a 1920x1080 band off a 3840x2160 frame) and a mouse reports ~1000 positions/s on the
/// thread the preview tick shares — a paint per pointer report starves the tick and stops the
/// animation. Every pinned paint clears the latch up front (`the_pan_was_drawn` in
/// `paint::render_pinned_preview_at`), so the paint carries the pan the pin holds at that moment and
/// spends the debt.
/// XREF: `src/ui/preview_window/pin_geometry.rs::{a_pan_owes_a_repaint, the_pan_owes_a_repaint, the_pan_was_drawn}`.
#[test]
fn a_pan_owes_the_loop_the_paint_that_carries_the_picture() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let hwnd = HWND(0x1000 as *mut _);
    let window = a_window_at(content);
    let dragging = || pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging));

    the_pan_was_drawn();
    assert!(
        !pin_is_panning(),
        "a pin with no hand on it is not a pan the loop keeps the frame cadence for"
    );

    stand_pin(Some(with_pin_zoom(
        overlay_pin(content, PinChrome::always()),
        3.0,
    )));
    assert!(begin_pin_pan(hwnd, &window), "the picture is taken hold of");
    assert!(
        pin_is_panning(),
        "and the loop knows the hand is carrying the picture rather than the window, which is \
         what its wait is paced by"
    );
    assert!(
        !the_pan_owes_a_repaint(),
        "a press that has not moved yet owes no paint"
    );

    super::probes::step_the_pin_drag_by(40, 25);
    unsafe { apply_pin_drag(hwnd) };

    assert!(
        dragging().is_some(),
        "the drag is still in the hand, so the paint is still owed to the loop"
    );
    assert!(
        the_pan_owes_a_repaint(),
        "the move wrote where the picture is and left the paint that shows it to the loop"
    );
    the_pan_was_drawn();
    assert!(
        !the_pan_owes_a_repaint(),
        "and the paint spends it: the picture on screen is the pan the pin holds"
    );

    // Same pointer position again: `apply_pin_drag`'s `drag.carried == point` early return means no
    // pan change and no new repaint debt.
    unsafe { apply_pin_drag(hwnd) };
    assert!(
        !the_pan_owes_a_repaint(),
        "a pointer that did not move owes no paint"
    );

    stand_pin(None);
    stand_pin(previous_pin);
}

/// The first press takes pointer capture before asking for the keyboard, and that order is what makes
/// a drag work on the first press: a freshly appeared pin is not the foreground window (nothing
/// activated it), so `press_the_pin` first begins the drag/resize (capture) and only then runs
/// `pin_model::pin_take_focus` (`set_focusable(true)` -> `SetForegroundWindow` -> `SetFocus` ->
/// `take_keyboard`; synchronous window-manager work that can deliver messages into this thread).
///
/// WHY: asked in the other order, the hand's first moves queue behind that work and a hand already
/// moving when the press lands drags nowhere ("first click-and-hold does nothing; second works").
/// GOTCHA: the z-order walk (`pin_lifecycle::the_window_behind`) is not on this press path — it is
/// deferred to `pin_window::hand_keyboard_back`; `pin_take_focus` only reads `GetForegroundWindow`.
///
/// The window is `RecordedPinWindow` because both halves are calls on the window: the capture a drag
/// takes and the focus/foreground/style a keyboard costs.
/// XREF: `src/ui/preview_window/pin_input.rs::press_the_pin`,
/// `src/ui/preview_window/pin_model.rs::pin_take_focus`.
#[test]
fn the_first_press_takes_the_pointer_before_it_asks_for_the_keyboard() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Corner picture with `PinFrame::Shaped`: the caption-strip press is a Move and the edge press a
    // Resize, the two ways a press takes hold of a pin.
    let room = work_area_at(0, 0);
    let content = (room.left, room.top, room.left + 400, room.top + 300);
    let caption = pinned_caption_height(96, None);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(400, 300);
        media.media_type = MediaType::StaticImage;
        *current = Some(media);
    }

    // x = 20 on the caption strip is left of every button (`pin_chrome::button_boxes` packs them
    // against the right edge), so the press falls through to `press_carries_the_pin`.
    let on_the_strip = 20;

    let hwnd = HWND(0x1000 as *mut _);
    let window = RecordedPinWindow::with(
        hwnd.0 as isize,
        Some((content.0 + on_the_strip, content.1 + caption + 100)),
        Some(content),
    );

    // Press with `wants_the_keyboard = true` (the pin is not the window in front).
    assert!(
        unsafe { press_the_pin(hwnd, on_the_strip, caption / 2, &window, true) },
        "a press on the caption is the pin's to act on"
    );

    let calls = window.calls();
    let at = |call: PinWindowCall| {
        calls
            .iter()
            .position(|seen| *seen == call)
            .unwrap_or_else(|| panic!("{call:?} was never asked of the window: {calls:?}"))
    };
    let pointer = at(PinWindowCall::Capture);
    for keyboard_work in [
        PinWindowCall::SetFocusable { focusable: true },
        PinWindowCall::SetForeground,
        PinWindowCall::SetFocus,
    ] {
        assert!(
            pointer < at(keyboard_work),
            "the pointer was taken at {pointer} and {keyboard_work:?} at {}: a drag whose press is \
             queued behind the window work is the first press that does nothing ({calls:?})",
            at(keyboard_work)
        );
    }
    assert!(
        matches!(
            pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging)),
            Some(PinDrag {
                action: PinDragAction::Move,
                ..
            })
        ),
        "and what the press armed is the drag a title bar begins"
    );

    // Edge press (`x = 2`: left edge via `pin.resize_edge`), also capture before the keyboard.
    let edge_window = RecordedPinWindow::with(
        hwnd.0 as isize,
        Some((content.0 + 2, content.1 + caption + 100)),
        Some(content),
    );
    assert!(
        unsafe { press_the_pin(hwnd, 2, caption + 100, &edge_window, true) },
        "a press on the window's own edge is the pin's to act on"
    );
    let calls = edge_window.calls();
    let at = |call: PinWindowCall| {
        calls
            .iter()
            .position(|seen| *seen == call)
            .unwrap_or_else(|| panic!("{call:?} was never asked of the window: {calls:?}"))
    };
    assert!(
        at(PinWindowCall::Capture) < at(PinWindowCall::SetForeground),
        "an edge press takes the pointer before the keyboard for the same reason a drag does: \
         {calls:?}"
    );
    let armed = pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging));
    assert!(
        matches!(armed, Some(PinDrag { action: PinDragAction::Resize(edge), .. }) if edge.left && !edge.top && !edge.right && !edge.bottom),
        "and what it armed is the resize of the left edge"
    );

    // Press with `wants_the_keyboard = false` (the pin already has the foreground): capture only, no
    // focus/foreground/style calls.
    let settled_window = RecordedPinWindow::with(
        hwnd.0 as isize,
        Some((content.0 + on_the_strip, content.1 + caption + 100)),
        Some(content),
    );
    assert!(
        unsafe { press_the_pin(hwnd, on_the_strip, caption / 2, &settled_window, false) },
        "the press is the pin's either way"
    );
    assert!(
        settled_window.calls().contains(&PinWindowCall::Capture)
            && !settled_window
                .calls()
                .contains(&PinWindowCall::SetForeground),
        "the pointer is taken and the keyboard is left alone: {:?}",
        settled_window.calls()
    );

    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// The message pump dispatches at most one `WM_MOUSEMOVE` per tick while `pin_is_resizing()`, then
/// breaks (`event_loop::run_preview_window`): a resize step composes the whole band through the
/// sampler and blocks in `DwmFlush` (`apply_pin_drag`), so dispatching every pointer report (up to
/// 1000/s) would starve the tick below that advances a playing picture. A move or pan only writes
/// state (`apply_pin_drag`), so the pump drains those.
#[test]
fn only_a_resize_is_a_drag_the_pump_takes_a_position_at_a_time() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .unwrap_or(content);
    let dragging = |action: Option<PinDragAction>| {
        with_pin(|pin| {
            pin.dragging = action.map(|action| PinDrag {
                from: (0, 0),
                window,
                action,
                delivered: true,
                carried: (i32::MIN, i32::MIN),
            });
        });
    };

    stand_pin(Some(with_pin_zoom(
        overlay_pin(content, PinChrome::always()),
        3.0,
    )));
    assert!(
        !pin_is_resizing() && !pin_is_panning(),
        "a pin with no hand on it is drag the pump paces nothing for"
    );

    // Move carries the window box; Pan writes `PinZoom::pan` and the repaint latch; neither composes
    // a band in the pointer's message, so neither is paced by the pump.
    dragging(Some(PinDragAction::Move));
    assert!(
        !pin_is_resizing() && !pin_is_panning(),
        "a window being carried is neither a resize nor a pan"
    );
    dragging(Some(PinDragAction::Pan { from: (0.0, 0.0) }));
    assert!(
        pin_is_panning() && !pin_is_resizing(),
        "and a pan of the picture is the loop's own paint rather than a step of the pump's"
    );

    // Resize: the one drag `apply_pin_drag` paints synchronously (band compose + `DwmFlush`).
    dragging(Some(PinDragAction::Resize(edge(false, false, true, true))));
    assert!(
        pin_is_resizing() && !pin_is_panning(),
        "a resize is the drag whose step is a band composed, so the pump takes one position a tick"
    );

    dragging(None);
    assert!(
        !pin_is_resizing(),
        "and a drag let go of is no longer one anything is paced for"
    );

    stand_pin(None);
    stand_pin(previous_pin);
}
