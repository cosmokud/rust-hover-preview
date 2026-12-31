use super::*;
use windows::Win32::UI::WindowsAndMessaging::{
    HC_ACTION, KBDLLHOOKSTRUCT, KBDLLHOOKSTRUCT_FLAGS, WM_KEYDOWN,
};

/// Test fixture: a pin up with no drag in hand and no keyboard claim.
fn a_pin_awaiting_a_press() {
    stand_pin(Some(PinnedPreview::for_test()));
}

/// A drag-installing press takes the pointer only when the drag record is installed; a failed
/// install releases capture instead.
///
/// ORDER: `PinWindow::pointer` -> `PinWindow::window_box` -> install `PinDrag` -> `capture` or
/// `release_capture`. A pointer refusal bails before the box is asked: a box alone is a drag
/// from the wrong origin. (Regression: capture was taken before the install, so a pin taken down
/// mid-press kept desktop mouse capture with no drag record to release it.)
#[test]
fn a_press_takes_the_pointer_for_its_drag_and_a_drag_it_cannot_begin_lets_it_go() {
    let _room = the_room_to_itself();

    let window = a_window_at((300, 200, 700, 600));
    let hwnd = HWND(0x1000 as *mut _);
    a_pin_awaiting_a_press();
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);

    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::Pointer(Some((300, 200))),
            PinWindowCall::WindowBox(Some((300, 200, 700, 600))),
            PinWindowCall::Capture,
        ],
        "a press that begins a drag takes the pointer, and asks for the pointer before the \
             box because the box alone is a drag from the wrong origin"
    );

    // No pin state: `begin_pin_drag` bails at the install and releases the pointer rather than
    // leaving capture held with no drag record to release it later.
    let window = a_window_at((300, 200, 700, 600));
    stand_pin(None);
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);

    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::Pointer(Some((300, 200))),
            PinWindowCall::WindowBox(Some((300, 200, 700, 600))),
            PinWindowCall::ReleaseCapture,
        ],
        "a drag that could not be installed lets the pointer go, because a window holding it \
             with nothing to release it takes every mouse message on the desktop"
    );
}

/// A press whose pointer or window box cannot be read takes no capture and installs no drag.
///
/// Both refusals model real `GetCursorPos`/`GetWindowRect` failures. ORDER: box is asked before
/// the drag is installed, so either refusal returns with `carried_drag()` `None` and no
/// `PinWindowCall::Capture`.
#[test]
fn a_press_that_cannot_be_measured_takes_nothing_at_all() {
    let _room = the_room_to_itself();

    for window in [
        RecordedPinWindow::with(0x1000, None, Some((300, 200, 700, 600))),
        RecordedPinWindow::with(0x1000, Some((300, 200)), None),
    ] {
        a_pin_awaiting_a_press();
        begin_pin_drag(HWND(0x1000 as *mut _), &window, PinDragAction::Move, true);

        assert!(
            !window
                .calls()
                .iter()
                .any(|call| matches!(call, PinWindowCall::Capture)),
            "{:?}: a drag that cannot be measured is not begun, and nothing is taken for it",
            window.calls()
        );
        assert!(
            carried_drag().is_none(),
            "{:?}: and no drag is left installed with no box to measure against",
            window.calls()
        );
    }
}

/// A drag's capture and release go through the same `PinWindow` seam; the release hands the
/// pointer back and repaints, and touches no external player window.
///
/// INVARIANT: `finish_pin_drag` releases capture before repaint whether or not a drag record was
/// found; with no drag it returns `false` after the release and does not repaint.
/// WHY no film player: a gesture moves only this app's window; the pinned film thumbnail
/// (`src/ui/preview_window/pin_film_thumbnail.rs`) is a source-window thumbnail the gesture
/// never touches.
#[test]
fn a_drag_lets_go_of_the_pointer_it_took() {
    let _room = the_room_to_itself();

    let window = a_window_at((300, 200, 700, 600));
    let hwnd = HWND(0x1000 as *mut _);
    a_pin_awaiting_a_press();
    begin_pin_drag(hwnd, &window, PinDragAction::Move, true);
    with_pin(|pin| pin.content = (900, 700, 1300, 1100));
    assert!(
        finish_pin_drag(hwnd, &window),
        "there was a drag to let go of"
    );

    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::Pointer(Some((300, 200))),
            PinWindowCall::WindowBox(Some((300, 200, 700, 600))),
            PinWindowCall::Capture,
            PinWindowCall::ReleaseCapture,
            PinWindowCall::Repaint,
        ],
        "the pointer is taken for the drag and given back when the drag is over, and the window \
             is drawn at where the hand left it — the pointer first, because a window still \
             holding it after the drag has gone eats every mouse message on the desktop"
    );

    // A second `finish_pin_drag` finds no drag record (the first took it): it still calls
    // `release_the_pointer` — a rebuild can drop a drag without releasing capture — then returns
    // false without repainting. The real `release_pin_capture`
    // (`src/ui/preview_window/pin_geometry.rs::release_pin_capture`) is a no-op unless this hwnd
    // holds capture; `RecordedPinWindow` records the call unconditionally.
    let after_the_first_end = window.calls().len();
    assert!(
        !finish_pin_drag(hwnd, &window),
        "a drag that is over is not ended twice"
    );
    assert_eq!(
        window.calls()[after_the_first_end..],
        vec![PinWindowCall::ReleaseCapture],
        "and the second end asks the window for nothing but the pointer — a repaint for a drag \
             that has already been let go of would draw a window nobody is carrying"
    );
}

#[test]
fn a_pinned_windows_bands_are_the_caption_above_it_and_the_bar_below_it() {
    // Caption band on top; a playing kind also loses the transport bar at the bottom.
    // At 96 dpi both bands are 30 px (`pinned_caption_height`, `pinned_transport_height`).
    let window = (100, 100, 500, 600);
    assert_eq!(
        content_box_of(window, 96, false, false, pinned_caption_height(96, None), 0),
        (100, 130, 500, 600)
    );
    assert_eq!(
        content_box_of(window, 96, true, false, pinned_caption_height(96, None), 0),
        (100, 130, 500, 570)
    );

    // Overlay-chrome kinds (`overlay == true`) return the window unchanged: chrome is drawn
    // over the media rather than taking bands from it.
    assert_eq!(
        content_box_of(window, 96, false, true, pinned_caption_height(96, None), 0),
        window
    );
    assert_eq!(
        content_box_of(window, 96, true, true, pinned_caption_height(96, None), 0),
        window
    );
}

/// Maps keys routed to the focused pin window to `PinCommand`; unmapped keys return `None` and
/// fall through to the window beneath.
///
/// CONTRACT: the gate is Windows routing the key to the focused pin, not a keyboard poll. Arrow
/// meaning for a focused text page is resolved later in
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request` (`text_caret::command_move`);
/// this table only names the commands.
#[test]
fn a_key_reaches_a_pin_by_being_the_one_the_keyboard_is_in() {
    for (vk, expected, name) in [
        (VK_LEFT.0 as i32, Some(PinCommand::Previous), "left"),
        (VK_UP.0 as i32, Some(PinCommand::CaretUp), "up"),
        (VK_RIGHT.0 as i32, Some(PinCommand::Next), "right"),
        (VK_DOWN.0 as i32, Some(PinCommand::CaretDown), "down"),
        (VK_PRIOR.0 as i32, Some(PinCommand::PageBack), "page up"),
        (VK_NEXT.0 as i32, Some(PinCommand::PageOn), "page down"),
        (VK_HOME.0 as i32, Some(PinCommand::PageTop), "home"),
        (VK_END.0 as i32, Some(PinCommand::PageBottom), "end"),
        (VK_ESCAPE.0 as i32, Some(PinCommand::Close), "escape"),
        (VK_SPACE.0 as i32, Some(PinCommand::TogglePlayback), "space"),
        (VK_RETURN.0 as i32, Some(PinCommand::PlayRow), "return"),
    ] {
        assert_eq!(
            pinned_key_command(vk),
            expected,
            "{name} is the key a pin answers with {expected:?}"
        );
    }

    // Unrelated keys (letters, Tab, Delete, Insert, LWin) map to None. The table also maps
    // `VK_F3` (FindNext) and `T` (NextSubtitle), which this negative list does not exercise.
    for vk in [VK_A.0 as i32, VK_C.0 as i32, 0x41, 0x09, 0x2E, 0x2D, 0x5B] {
        assert_eq!(
            pinned_key_command(vk),
            None,
            "{vk:#x} is nobody's to answer with"
        );
    }
}

/// Hook command indices decode to the same `PinCommand`s as the pin window table: index 3 is
/// `TogglePlayback` (`Space`) and `PIN_COMMAND_PIN_KEY` is `PinKey`.
///
/// CONTRACT: `PIN_COMMAND_PIN_KEY < PIN_COMMAND_COUNT`; unknown index 14 decodes to `None`.
#[test]
fn the_hooks_command_numbers_name_the_same_commands_the_pin_does() {
    assert_eq!(
        hook_pin_key_command(3),
        Some(PinCommand::TogglePlayback),
        "the table's `Space` row is the play/pause where the key is not the pin key"
    );
    assert_eq!(
        hook_pin_key_command(crate::app::seam::PIN_COMMAND_PIN_KEY),
        Some(PinCommand::PinKey),
        "and the pin key's own command where it is"
    );
    assert_eq!(hook_pin_key_command(14), None);
    assert!(
        (crate::app::seam::PIN_COMMAND_PIN_KEY as usize) < crate::app::seam::PIN_COMMAND_COUNT,
        "the pin key's own command has a counter reserved for it"
    );
}

/// Repeat-suppressed key filter: `Space` (`TogglePlayback`/`PinKey`) and `Return` (`PlayRow`/open)
/// act once per press (`KEY_REPEAT` bit set -> `None`); arrows and page keys repeat.
#[test]
fn a_key_this_app_is_still_holding_is_pressed_once() {
    let held = KEY_REPEAT;

    assert_eq!(
        pinned_key_down_command(VK_SPACE.0 as i32, 0),
        Some(PinCommand::TogglePlayback),
        "a Space pressed is a play/pause"
    );
    assert_eq!(
        pinned_key_down_command(VK_SPACE.0 as i32, held),
        None,
        "and a Space held is one press, not a sound flickering for as long as it is down"
    );
    assert_eq!(
        pinned_key_down_command(VK_LEFT.0 as i32, held),
        Some(PinCommand::Previous),
        "while an arrow held still walks, which is what holding one is for"
    );
    assert_eq!(
        pinned_key_down_command(VK_RETURN.0 as i32, 0),
        Some(PinCommand::PlayRow),
        "a Return pressed plays the picked row — or, with no pick, is the open key"
    );
    assert_eq!(
        pinned_key_down_command(VK_RETURN.0 as i32, held),
        None,
        "and a Return held is one press, not a hand-over at the repeat rate — in a detached \
         window, which stays up for the asking, without limit"
    );
}

/// A Space press targets the player of the media kind on screen: `Video`/`NativeVideo` ->
/// `PinToggle::Video` (transport), `Audio` -> `PinToggle::Audio` (card clock).
///
/// WHY: routing by key rather than media kind would leave a film unpausable or move a card
/// clock nothing is playing to.
#[test]
fn a_space_is_the_pause_of_the_player_the_file_is_played_by() {
    for kind in [MediaType::NativeVideo, MediaType::Video] {
        assert_eq!(
            pin_toggle_target(Some(kind)),
            PinToggle::Video,
            "{kind:?} is played by the pin's own transport, which is what a Space in one holds"
        );
    }

    assert_eq!(
        pin_toggle_target(Some(MediaType::Audio)),
        PinToggle::Audio,
        "a sound is played by the clock behind its card, and that clock is what a Space moves"
    );
}

/// A Space on a non-played kind (`StaticImage`, `AnimatedGif`, `Pdf`, `Text`, `Archive`) or no
/// media maps to `PinToggle::None`; the press is swallowed and touches nothing.
#[test]
fn a_space_pressed_on_something_that_is_not_playing_does_nothing() {
    for kind in [
        MediaType::StaticImage,
        MediaType::AnimatedGif,
        MediaType::Pdf,
        MediaType::Text,
        MediaType::Archive,
    ] {
        assert_eq!(
            pin_toggle_target(Some(kind)),
            PinToggle::None,
            "{kind:?} is drawn rather than played, so there is no player for a Space to hold"
        );
    }

    assert_eq!(
        pin_toggle_target(None),
        PinToggle::None,
        "and a pin with no media up has no player at all for a key to be about"
    );
}

/// `pinned_audio_after_seek`: a seek of a playing sound leaves it playing (`started` restarted,
/// `paused` `None`); a seek of a held sound only moves the hold.
///
/// INVARIANT: `paused: Some` is never returned while a player is playing; a player that fails
/// to come up yields `started: None` (no clock), not a hold.
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::pinned_audio_after_seek`,
/// `settle_pinned_audio_seek`.
#[test]
fn a_seek_of_a_playing_sound_leaves_it_playing() {
    let (started, from, held) = pinned_audio_after_seek(true, true, 90.0);
    assert!(started.is_some(), "a player came up for the second named");
    assert_eq!(from, 90.0, "and the card's clock is counted from it");
    assert_eq!(
        held, None,
        "while a sound that is playing is not left recorded as held"
    );

    // Next seek sees `paused == None` (was playing): restarts a player at 30 s, still no hold.
    let (started, from, held) = pinned_audio_after_seek(held.is_none(), true, 30.0);
    assert!(
        started.is_some(),
        "and it is a real seek, with a player of its own"
    );
    assert_eq!(from, 30.0, "begun at the second the hand named");
    assert_eq!(held, None, "and still nothing held over it");

    // Player failed to come up: no clock (`started: None`), not a hold.
    assert_eq!(
        pinned_audio_after_seek(true, false, 90.0),
        (None, 90.0, None),
        "a sound with no player behind it has neither a clock nor a pause"
    );

    // Held sound: the seek moves the hold (`Some(90.0)`) without starting a player.
    assert_eq!(
        pinned_audio_after_seek(false, false, 90.0),
        (None, 90.0, Some(90.0)),
        "a seek of a held sound moves the hold rather than starting it"
    );
}

/// `Normalize` uses ITU-R BS.1770 integrated loudness (`ebur128` `Summary` `I:`), not sample
/// peak: two files measuring `-13.3 LUFS` with true peaks `0.0` and `-1.9 dBFS` get the same gain
/// (`-0.7 dB` against `NORMALIZE_TARGET_LUFS = -14.0`), whereas peak normalization put them ~2 dB
/// apart.
///
/// The two `ebur128` reports below are verbatim fixtures for those measurements.
#[test]
fn a_files_loudness_and_not_its_peak_is_what_normalize_measures() {
    const LIMITED_MASTER: &str = "\
[Parsed_ebur128_0 @ 00000204639ecd80] t: 183.499979 TARGET:-23 LUFS    M:-94.7 S:-94.6     I: -13.3 LUFS       LRA:   4.6 LU  FTPK: -87.9 -87.6 dBFS  TPK:   0.0   0.0 dBFS
[Parsed_ebur128_0 @ 00000204639ecd80] Summary:

  Integrated loudness:
    I:         -13.3 LUFS
    Threshold: -23.4 LUFS

  Loudness range:
    LRA:         4.6 LU
    Threshold: -33.4 LUFS
    LRA low:   -16.4 LUFS
    LRA high:  -11.8 LUFS

  True peak:
    Peak:        0.0 dBFS
";
    const LESS_LIMITED_MASTER: &str = "\
[Parsed_ebur128_0 @ 00000193854524c0] Summary:

  Integrated loudness:
    I:         -13.3 LUFS
    Threshold: -23.4 LUFS

  Loudness range:
    LRA:         4.3 LU
    Threshold: -33.4 LUFS
    LRA low:   -16.2 LUFS
    LRA high:  -11.9 LUFS

  True peak:
    Peak:       -1.9 dBFS
";

    let limited =
        audio_gain_from_report(LIMITED_MASTER).expect("a loudness report is a gain to apply");
    let less_limited =
        audio_gain_from_report(LESS_LIMITED_MASTER).expect("a loudness report is a gain to apply");

    // -13.3 LUFS against the -14.0 target is -0.7 dB: linear gain 10^(-0.7/20) = 0.9226.
    // Both reports yield the same gain (within 0.01), independent of their true peaks.
    assert!(
        (limited - less_limited).abs() < 0.01,
        "two files of the same loudness were played {} dB apart",
        20.0 * (limited / less_limited).abs().log10()
    );
    assert!(
        (limited - 0.9226).abs() < 0.001,
        "a file at -13.3 LUFS is played at the target, not at its own peak: {} is not -0.7 dB",
        limited
    );

    // Quiet file: -30.0 LUFS wants +16 dB, but -6.0 dBFS peak has 5 dB of headroom under
    // NORMALIZE_PEAK_CEILING_DBFS (-1.0): gain is clamped to 10^(5/20) = 1.7783.
    let quiet = audio_gain_from_report(
        "\
[Parsed_ebur128_0 @ 00000193854524c0] Summary:

  Integrated loudness:
    I:         -30.0 LUFS

  True peak:
    Peak:       -6.0 dBFS
",
    )
    .expect("a quiet file is measured all the same");
    assert!(
        (quiet - 1.7783).abs() < 0.001,
        "a quiet file is lifted as far as its own headroom allows, not clipped past it: {}",
        quiet
    );

    // `Peak: -inf` -> non-finite -> `audio_gain_from_report` returns `None`. `finish_gain_scan`
    // (`src/ui/preview_window/audio_engine.rs::finish_gain_scan`) stores `unwrap_or(1.0)`, so with
    // `Normalize` on the file is played with a neutral `volume=1.0000` filter and never lifted.
    assert_eq!(
        audio_gain_from_report(
            "\
[Parsed_ebur128_0 @ 0000010db76efe00] Summary:

  Integrated loudness:
    I:         -70.0 LUFS

  True peak:
    Peak:       -inf dBFS
"
        ),
        None,
        "a file with nothing to hear is left as it is rather than lifted off its floor"
    );
}

/// A measured `Normalize` gain forces an FFmpeg filter the Windows media engine cannot take:
/// `player_for_gain` routes the file to `Player::Ffmpeg` even when the probe said `Native`, and
/// every runtime question about the playing sound must go through `playing_player`, never
/// `track.player`.
#[test]
fn a_gain_puts_a_probed_native_sound_on_ffmpegs_player() {
    // Some(1.0) is a measured gain (file already at target), not unmeasured: still FFmpeg.
    assert_eq!(
        player_for_gain(Player::Native, true, Some(1.0)),
        Player::Ffmpeg,
        "a measured gain of one is still FFmpeg's filter, so FFmpeg is what plays the file"
    );

    // Unmeasured (hover before the scan answers): keeps the probed player.
    assert_eq!(
        player_for_gain(Player::Native, true, None),
        Player::Native,
        "a file nothing has measured is played by the engine that was probed for it"
    );

    // Probed Native with a measured gain -> FFmpeg.
    assert_eq!(
        player_for_gain(Player::Native, true, Some(1.38)),
        Player::Ffmpeg,
        "a measured gain is FFmpeg's filter, so FFmpeg is what plays the file"
    );

    // Normalize off: gain ignored, probed player stays.
    assert_eq!(
        player_for_gain(Player::Native, false, Some(1.38)),
        Player::Native,
        "a gain measured while Normalize was off is not applied, so nothing moves the file"
    );

    // Probed Ffmpeg stays Ffmpeg: the rule only moves Native -> Ffmpeg, never back.
    assert_eq!(
        player_for_gain(Player::Ffmpeg, true, Some(1.0)),
        Player::Ffmpeg,
        "a file the engine cannot decode stays with FFmpeg"
    );
}

/// A key-held sound's card is drawn at the held second: the FFmpeg player is ended to pause it,
/// so the elapsed-time clock is gone and `paused_at` is the only position source.
#[test]
fn a_sound_a_key_held_is_drawn_where_it_was_held() {
    let _room = the_room_to_itself();
    // Hover clock (no pin): loop rule is `config.audio_loop` via `pin_audio_loops`, not the
    // pin's `End of File`. Stood explicitly so leftover pin state cannot decide it.
    stand_pin(None);
    let (_folder, path) = a_sound_of_three_minutes();

    // FFmpeg app clock: `from + started.elapsed()`; a mid-file start (`from = 30`) draws at
    // `30 + 10 = 40` s, not at 0. UNIT: seconds.
    let started = Instant::now() - Duration::from_secs(10);
    let (playing, length) = audio_clock(&path, Some(started), 30.0, None);
    assert!(
        playing.is_some_and(|at| (at - 40.0).abs() < 0.5),
        "thirty seconds into a file plus ten of playing is forty: {playing:?}"
    );
    assert_eq!(length, Some(180.0), "and the whole is the file's own");

    // `paused_at` wins over the clock for any player: a held sound draws at the held second.
    assert_eq!(
        audio_clock(&path, Some(started), 30.0, Some(67.0)).0,
        Some(67.0),
        "a held sound stands at the second it stopped at"
    );
    assert_eq!(
        audio_clock(&path, None, 0.0, Some(67.0)).1,
        Some(180.0),
        "and the whole it is measured against is still the file's own"
    );

    // No started player and an Ffmpeg track -> position None (duration still the file's own).
    assert_eq!(
        audio_clock(&path, None, 0.0, None).0,
        None,
        "a card with nothing playing it has no clock to draw"
    );

    // Non-self-looping FFmpeg clock clamps `elapsed.min(duration)`, never wraps: a container
    // length is a header reading, slightly off for some formats, so wrapping on it would snap
    // the bar to 0:00 just before the real pass end and back (`wrap_audio_player` relies on
    // `reached_the_end`).
    //
    // Loop switch off (`LoopSwitch(false)`): `player_loops_itself(config.audio_loop, from)` is
    // false, so this is the clamping clock; a self-looping player has no exit and wraps modulo
    // duration instead.
    let _loop_off = LoopSwitch::put(false);
    let at = Instant::now() - Duration::from_secs(180);
    assert_eq!(
        audio_clock(&path, Some(at), 0.0, None).0,
        Some(180.0),
        "a sound at the whole of the file is drawn at the whole of the file"
    );

    let past = Instant::now() - Duration::from_secs(183);
    assert_eq!(
        audio_clock(&path, Some(past), 0.0, None).0,
        Some(180.0),
        "and a sound a moment past what the header said is still at the end of it, not at the start"
    );

    let _ = std::fs::remove_dir_all(&_folder);
}

/// Native-engine sound length: the file's own length first, engine estimate fallback.
///
/// For a raw ADTS AAC stream the file length is frame-counted
/// (`src/readers/aac_stream.rs::duration`) while the engine estimates from bit rate; the card
/// bar and seek use this answer.
#[test]
fn a_native_sounds_length_is_the_one_its_own_file_answers_for() {
    assert_eq!(
        native_length(Some(160.0), Some(174.753745)),
        Some(160.0),
        "the file's own length is the whole a card's bar is a share of"
    );
    assert_eq!(
        native_length(None, Some(174.753745)),
        Some(174.753745),
        "and where the file says nothing, the engine's own answer is the one there is"
    );
    assert_eq!(
        native_length(None, None),
        None,
        "a sound neither of them knows the length of is drawn with no whole at all"
    );
}

/// Test guard for `config.audio_loop` (the hover loop switch); restores the previous value on
/// drop. Same pattern as `src/ui/preview_window/tests/pin_audio_seek.rs::SeekSettings`.
struct LoopSwitch {
    was: bool,
}

impl LoopSwitch {
    fn put(loop_: bool) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = std::mem::replace(&mut config.audio_loop, loop_);

        Self { was }
    }
}

impl Drop for LoopSwitch {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.audio_loop = self.was;
        }
    }
}

/// Test fixture: a 180 s MP3 written to a temp dir and remembered through
/// `audio_track::remember` (`Player::Ffmpeg`, rate 44100, 2 channels, 192 kbps, duration 180.0).
/// UNIT: seconds.
fn a_sound_of_three_minutes() -> (PathBuf, PathBuf) {
    let folder = std::env::temp_dir().join("rust-hover-preview-audio-clock");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("song.mp3");
    std::fs::write(&path, b"ID3\x04\x00\x00\x00\x00\x00\x00\x10\x00\x00\x00")
        .expect("a written file");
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

    (folder, path)
}

/// A self-looping player (`player_loops_itself` true: `pin_audio_loops()` true and start 0.0)
/// never exits, so `audio_clock` wraps elapsed time modulo duration instead of clamping.
///
/// Hover case (`stand_pin(None)` + `LoopSwitch(true)`): 2 passes + 42 s lands at 42 s of the
/// third pass; 6 passes + 179.7 s stays below 180 s (never pinned at EOF).
#[test]
fn the_clock_of_a_player_that_loops_itself_goes_round_with_it() {
    let _room = the_room_to_itself();
    // Hover clock again: no pin up, so `pin_audio_loops` reads `config.audio_loop`.
    stand_pin(None);
    let _loop_on = LoopSwitch::put(true);
    let (_folder, path) = a_sound_of_three_minutes();

    // `from = 0.0`: elapsed = 180*2 + 42 = 402 s -> 402 % 180 = 42 s.
    let three = Instant::now() - Duration::from_secs_f64(180.0 * 2.0 + 42.0);
    let (playing, length) = audio_clock(&path, Some(three), 0.0, None);
    assert_eq!(length, Some(180.0), "and the whole is still the file's own");
    assert!(
        playing.is_some_and(|at| (at - 42.0).abs() < 0.5),
        "two passes and forty-two seconds on is forty-two seconds in: {playing:?}"
    );

    // Many passes: 180*6 + 179.7 = 1259.7 s -> % 180 = 179.7 s, strictly below the length.
    let many = Instant::now() - Duration::from_secs_f64(180.0 * 6.0 + 179.7);
    assert!(
        audio_clock(&path, Some(many), 0.0, None)
            .0
            .is_some_and(|at| at < 180.0),
        "a clock for a player that goes round itself is never left at the end of the file"
    );

    let _ = std::fs::remove_dir_all(&_folder);
}

/// The pin's keyboard claim (`PinState::Up.keyboard`) is written only on Windows' focus answer
/// (`take_keyboard(.., arrived == true)`), cleared on deactivation (`pin_release_focus`) and on
/// pin end (`end_pin`), and starts `None` on every `install`.
///
/// WHY: a window hidden while still holding focus leaves Windows to pick what to activate next,
/// and the claim is what teardown checks before handing the keyboard back; a stale claim on a
/// road out would hand the keyboard to a gone window. Live focus is a separate question:
/// `GetFocus` via `src/ui/preview_window/pin_model.rs::pin_is_focused`.
#[test]
fn the_keyboard_is_dropped_on_every_road_out_of_a_pin() {
    let _room = the_room_to_itself();

    install(PinnedPreview::for_test());
    assert!(
        !pin_holds_a_keyboard(),
        "a pin that has just come up has taken no keyboard, so owes nobody a handover"
    );

    // `WA_INACTIVE` -> `pin_release_focus` -> `release_keyboard`: user clicked elsewhere, claim
    // dropped and nothing to hand back.
    take_keyboard(0x2000, true);
    pin_release_focus();
    assert!(
        !pin_holds_a_keyboard(),
        "losing the focus drops the claim with it"
    );

    // Pin end: drops the claim (`end_pin` sees `ended.keyboard`) and hands the keyboard back
    // through the `PinWindow` seam.
    take_keyboard(0x2000, true);
    end_pin(Reason::Closed, &Win32PinWindow);
    assert!(
        !pin_holds_a_keyboard(),
        "a pin that is over holds no keyboard, and remembers no window to hand it back to"
    );
}

/// Pin-key answers for the second shortcut press: a collapsed bubble is restored, a standing
/// pin is closed.
///
/// `pin_key_restores_bubble`: `collapsed` && `!bubble_focused` &&
/// (`listing_reaches` || `shortcut_reach`); `listing_reaches` = `mode != InFocusOnly` &&
/// `explorer_focused`; `shortcut_reach` = `shortcut_reaches_the_pin` (`Global` anywhere;
/// `ExplorerOnly` with listing in front; `InFocusOnly` with Follow Selection + focused listing
/// item). `bubble_focused` excludes a focused bubble, which answers its own Space.
/// `pin_key_closes_the_pin`: `focused` || `global_mode` ||
/// (`document_window_focused` && `prioritize_shortcuts`), and not `model_band`.
#[test]
fn the_pin_key_closes_a_standing_pin_and_brings_a_bubble_back() {
    use crate::config::config::PinShortcutsMode;

    // Bubble: ExplorerOnly needs the listing in front; Global anywhere; a focused bubble is excluded.
    assert!(pin_key_restores_bubble(
        true,
        PinShortcutsMode::ExplorerOnly,
        true,
        false,
        false
    ));
    assert!(
        !pin_key_restores_bubble(
            true,
            PinShortcutsMode::ExplorerOnly,
            false,
            false,
            false
        ),
        "a bubble behind another program is not brought back by a key that program's without Global Mode"
    );
    assert!(
        pin_key_restores_bubble(true, PinShortcutsMode::Global, false, true, false),
        "Global Mode brings a bubble back from wherever the shortcut is pressed"
    );
    assert!(!pin_key_restores_bubble(
        false,
        PinShortcutsMode::Global,
        true,
        true,
        false
    ));
    assert!(
        !pin_key_restores_bubble(true, PinShortcutsMode::Global, true, true, true),
        "a bubble that holds the keyboard answers its own Space, so the counted press is not answered twice"
    );
    assert!(
        !pin_key_restores_bubble(true, PinShortcutsMode::InFocusOnly, true, false, false),
        "In-Focus Only leaves a bubble behind the listing alone while the pin follows nothing"
    );
    assert!(
        pin_key_restores_bubble(true, PinShortcutsMode::InFocusOnly, true, true, false),
        "and reaches it while the listing in front follows the pin, the same in-focus reach the standing pin has"
    );

    // Standing pin: focused closes; unfocused only via Global Mode (or document window +
    // Prioritize Shortcuts).
    assert!(
        pin_key_closes_the_pin(true, false, false, false, false),
        "a focused pin closes on its own pin key with Global Mode off"
    );
    assert!(
        !pin_key_closes_the_pin(false, false, false, false, false),
        "a pin behind another program is not closed by a key thrown at that program"
    );
    assert!(
        pin_key_closes_the_pin(false, true, false, false, false),
        "Global Mode closes a standing pin wherever the key is pressed"
    );
    assert!(
        pin_key_closes_the_pin(true, true, false, false, false),
        "and a focused pin still closes with it on"
    );

    // Document window (Chromium page): the pin reaches the key only with Prioritize Shortcuts on.
    assert!(
        !pin_key_closes_the_pin(false, false, true, false, false),
        "a document's page keeps its own Space while Prioritize Shortcuts is off"
    );
    assert!(
        pin_key_closes_the_pin(false, false, true, true, false),
        "and the pin closes on it where Prioritize Shortcuts took the key from the page"
    );

    // Model band middle press is f3d's pan; the pin key does not close it.
    assert!(
        !pin_key_closes_the_pin(true, true, false, true, true),
        "a middle press on a model's band is the engine's pan, not the pin key"
    );
}

/// `a_space_shortcut_is_in_charge_of` is true for Video, NativeVideo and Audio only: those kinds
/// have a Space play/pause shortcut the pin key leaves in charge unless `Prioritize Shortcuts`
/// is on; pictures, pages and archives have none.
#[test]
fn a_space_is_a_shortcut_of_a_media_pin_and_nothing_else() {
    for kind in [MediaType::Video, MediaType::NativeVideo, MediaType::Audio] {
        assert!(
            a_space_shortcut_is_in_charge_of(Some(kind)),
            "{kind:?} is played, so its Space is the play/pause"
        );
    }

    for kind in [
        MediaType::StaticImage,
        MediaType::AnimatedGif,
        MediaType::Pdf,
        MediaType::Text,
        MediaType::Archive,
    ] {
        assert!(
            !a_space_shortcut_is_in_charge_of(Some(kind)),
            "{kind:?} is drawn rather than played, so a Space is the pin key's own"
        );
    }

    assert!(!a_space_shortcut_is_in_charge_of(None));
}

/// `bubble_space_command`: Video/NativeVideo/Audio -> `TogglePlayback` while
/// `Prioritize Shortcuts` is off, else `PinKey` (restores the bubble); all other kinds and
/// `None` -> `PinKey` always.
#[test]
fn a_bubbles_space_keeps_the_media_shortcut_only_where_prioritize_shortcuts_is_off() {
    for kind in [MediaType::Video, MediaType::NativeVideo, MediaType::Audio] {
        assert_eq!(
            bubble_space_command(Some(kind), false),
            PinCommand::TogglePlayback,
            "{kind:?} keeps its play/pause while Prioritize Shortcuts is off"
        );
        assert_eq!(
            bubble_space_command(Some(kind), true),
            PinCommand::PinKey,
            "and Prioritize Shortcuts gives the key to the pin mode shortcut"
        );
    }

    for kind in [
        Some(MediaType::StaticImage),
        Some(MediaType::Pdf),
        Some(MediaType::Text),
        None,
    ] {
        assert_eq!(
            bubble_space_command(kind, false),
            PinCommand::PinKey,
            "{kind:?} has no Space shortcut for the pin key to leave in charge"
        );
    }
}

/// `the_pin_takes_the_file_up(arriving) == arriving || pinned()`: the pin key's file arrives
/// with no pin standing (`arriving == true`); a non-arriving install steps onto a pin that must
/// still be up.
///
/// WHY: the watchdog can end a hung pin from its own thread between pick and install; the
/// state-writing take-up must not rebuild a pin with no window. (Regression: the guard once
/// required `pinned()` for arrivals too, dropping every pin-key take-up from a hover.)
#[test]
fn the_file_the_pin_key_asks_for_is_taken_up_with_no_pin_standing() {
    let _room = the_room_to_itself();

    let arrival = PreviewMessage::Pin {
        path: PathBuf::from("a-film-the-key-was-pressed-on.mkv"),
        rect: (100, 80, 420, 320),
        arriving: true,
    };
    let stepping = PreviewMessage::Pin {
        path: PathBuf::from("a-file-stepped-onto-a-pin.mkv"),
        rect: (100, 80, 420, 320),
        arriving: false,
    };
    let arrival_is_taken_up = |request: &PreviewMessage| match request {
        PreviewMessage::Pin { arriving, .. } => the_pin_takes_the_file_up(*arriving),
        _ => panic!("the key's request is a take-up"),
    };

    // No pin standing: the key's arrival (`arriving: true`) is still taken up.
    stand_pin(None);
    assert!(!pinned(), "nothing is up before the key is answered");
    assert!(
        arrival_is_taken_up(&arrival),
        "the file the key asked for is the pin arriving, and the take-up is what puts the pin up"
    );
    assert!(
        !arrival_is_taken_up(&stepping),
        "while a file stepping onto a pin that has gone is still refused: the watchdog ends a \
         hung pin from its own thread, and the take-up writes the pin's state whole"
    );

    // A non-arriving install on a gone pin is refused; an up pin accepts it.
    stand_pin(Some(PinnedPreview::for_test()));
    assert!(pinned(), "a pin stands");
    assert!(
        arrival_is_taken_up(&stepping),
        "a file stepping onto a pin that is up is the window showing another file"
    );

    stand_pin(None);
}

/// Test guard for `config.pin_mode_audio_end_of_file` (pin `End of File`); restores the
/// previous value on drop (same pattern as `LoopSwitch` and
/// `src/ui/preview_window/tests/pin_audio_seek.rs::SeekSettings`).
struct EndOfFileSwitch {
    was: PinEndOfFile,
}

impl EndOfFileSwitch {
    fn put(end_of_file: PinEndOfFile) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = std::mem::replace(&mut config.pin_mode_audio_end_of_file, end_of_file);

        Self { was }
    }
}

impl Drop for EndOfFileSwitch {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_mode_audio_end_of_file = self.was;
        }
    }
}

/// `pin_audio_loops` decides by `pinned()`, not by path: pinned ->
/// `pin_mode_audio_end_of_file == Loop`; hover -> `config.audio_loop`.
///
/// WHY no path check: `swap_pinned_media` starts the incoming sound's player before it writes
/// the pin's new path, so a path-based check saw "no pin" and used the hover loop (default
/// true). A self-looping player never exits -> `End of File` never read, `audio_clock` frozen at
/// the file end (`player_loops_itself`). Test stands `LoopSwitch(true)` and
/// `EndOfFileSwitch(Continue)` with a pin up showing another file.
#[test]
fn a_sound_a_pin_is_about_to_show_is_begun_with_the_pin_s_end_of_file() {
    let _room = the_room_to_itself();
    let _hover_loops = LoopSwitch::put(true);
    let _end_of_file = EndOfFileSwitch::put(PinEndOfFile::Continue);

    // No pin: hover switch (`audio_loop = true`) -> pin_audio_loops true, self-looping at start 0.0.
    stand_pin(None);
    assert!(
        pin_audio_loops(),
        "a hovered sound goes round where the hover's own Loop says so"
    );
    assert!(
        player_loops_itself(pin_audio_loops(), 0.0),
        "and a hovered sound begun at the beginning of its file is one the player loops itself"
    );

    // Pin up (even showing another file): pin rule `Continue` -> pin_audio_loops false -> not
    // self-looping.
    stand_pin(Some(PinnedPreview {
        path: PathBuf::from("the-file-the-pin-is-showing.mp3"),
        ..PinnedPreview::for_test()
    }));

    assert!(
        !pin_audio_loops(),
        "the sound a pin is about to show goes round by the pin's own `End of File`, not by the hover's Loop"
    );
    assert!(
        !player_loops_itself(pin_audio_loops(), 0.0),
        "so it is not begun as a player that loops itself: its end is read, and Jump is what it asks for"
    );

    stand_pin(None);
}

/// `a_taken_up_sound_is_begun_again(player, hover_loops, pin_loops, from)` =
/// `a_player_loops_itself(player, hover_loops, from) &&
/// !a_player_loops_itself(player, pin_loops, from)`.
///
/// WHY: a pin taken up on a sound the hover is already playing starts no new player; if the
/// hover's player loops itself while the pin's `End of File` says `Jump`/`Pause`, the pin rule
/// is unreachable forever (`take_up_pinned_audio`). FFmpeg's `-loop` returns to `-ss`, so a
/// mid-file start never loops itself; the media engine's `SetLoop` loops the whole source at any
/// start position, so a mid-file take-up under `Audio Seek = Remember` still disagrees.
#[test]
fn a_sound_a_pin_takes_up_is_begun_again_only_where_the_two_rules_disagree() {
    assert!(
        a_taken_up_sound_is_begun_again(Player::Ffmpeg, true, false, 0.0),
        "a sound the hover began looping itself, under a pin whose own end of file is Jump, is one the pin has to begin again"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(Player::Ffmpeg, true, true, 0.0),
        "where both rules say a sound goes round, there is nothing for the pin to begin again"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(Player::Ffmpeg, false, true, 0.0),
        "and a sound the hover plays once is not begun again for a pin that loops it either"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(Player::Ffmpeg, true, false, 30.0),
        "ffplay -loop returns to its -ss start, so a sound the hover began half way into its file has no loop of its own"
    );
    assert!(
        a_taken_up_sound_is_begun_again(Player::Native, true, false, 0.0),
        "the media engine loops the whole source from the beginning too"
    );
    assert!(
        a_taken_up_sound_is_begun_again(Player::Native, true, false, 30.0),
        "and engine.SetLoop(true) loops the whole source whatever second playback began at, so a remembered-position take-up under Jump still disagrees"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(Player::Native, true, true, 30.0),
        "where the pin also wants Loop there is nothing to begin again"
    );
}

/// `a_pass_end_is_owed(player, hover_loops, pin_loops, from, played, duration)` is
/// `a_taken_up_sound_is_begun_again(..)` && `played > A_PASS_END_MARGIN` && `duration` known &&
/// `duration - played > A_PASS_END_MARGIN` (0.5 s).
///
/// WHY: restarting mid-phrase is an audible gap; play the pass out and apply the pin rule at the
/// seam. No known duration -> no seam to aim at; end within 0.5 s -> next tick's seam, restart
/// is indistinguishable; played within the first 0.5 s -> no wrap baseline (`from`, see
/// `a_sound_has_gone_round`), restart is equally inaudible.
#[test]
fn a_pass_end_is_owed_only_where_there_is_a_seam_to_apply_it_at() {
    assert!(
        a_pass_end_is_owed(Player::Ffmpeg, true, false, 0.0, 4.0, Some(180.0)),
        "a looping hover taken up by a pin that continues at the end of the file has a long pass left: it is played out and owed its end"
    );
    assert!(
        a_pass_end_is_owed(Player::Native, true, false, 30.0, 34.0, Some(180.0)),
        "a native sound taken up at a remembered mid-file position is owed its seam too"
    );
    assert!(
        !a_pass_end_is_owed(Player::Ffmpeg, true, false, 0.0, 0.2, Some(180.0)),
        "a take-up within the first 0.5 s has no wrap baseline to read a seam against, so it is begun again at once"
    );
    assert!(
        !a_pass_end_is_owed(Player::Native, true, false, 0.0, 0.4, Some(180.0)),
        "and the same for the media engine"
    );
    assert!(
        !a_pass_end_is_owed(Player::Ffmpeg, true, false, 0.0, 179.8, Some(180.0)),
        "a file whose end is already at hand is the next tick's seam, so it is begun again as it always was"
    );
    assert!(
        !a_pass_end_is_owed(Player::Ffmpeg, true, false, 0.0, 4.0, None),
        "a length nothing here can name leaves no seam to aim at, so the sound is begun again"
    );
    assert!(
        !a_pass_end_is_owed(Player::Ffmpeg, true, true, 0.0, 4.0, Some(180.0)),
        "where both rules say the sound goes round there is nothing owed"
    );
}

/// `native_audio_pass_end(end_of_file, looping, ended, position, duration)`: a looping engine
/// session never fires `ENDED`, so `Jump`/`Pause` read the pass seam off its clock; a session
/// begun once under `Loop` fired `ENDED` and asks to be begun again; a looping session under
/// `Loop` owns its own wrap.
///
/// Regression: a native sound taken up from a hover at a remembered position kept the hover's
/// `SetLoop(true)` engine under `End of File = Jump`; `audio_ended()` never fired, so the card
/// looped forever instead of jumping, and only a manual Next (fresh pinned player, loop off)
/// made later ends work.
#[test]
fn native_audio_pass_end_reads_a_looping_engines_seam_and_restarts_a_stopped_one() {
    assert_eq!(
        native_audio_pass_end(
            PinEndOfFile::Continue,
            true,
            false,
            Some(179.98),
            Some(180.0)
        ),
        Some(PinPassEnd::Walk),
        "a self-looping engine under Jump jumps at the seam even though ENDED never came"
    );
    assert_eq!(
        native_audio_pass_end(PinEndOfFile::Continue, true, false, Some(90.0), Some(180.0)),
        None,
        "mid-file a looping engine under Jump asks for nothing"
    );
    assert_eq!(
        native_audio_pass_end(PinEndOfFile::Pause, true, false, Some(179.98), Some(180.0)),
        Some(PinPassEnd::Held),
        "and under Pause it holds the card at 0:00 at the same seam"
    );
    assert_eq!(
        native_audio_pass_end(
            PinEndOfFile::Continue,
            false,
            true,
            Some(179.98),
            Some(180.0)
        ),
        Some(PinPassEnd::Walk),
        "a session begun once ends by its own ENDED"
    );
    assert_eq!(
        native_audio_pass_end(
            PinEndOfFile::Continue,
            false,
            false,
            Some(179.99),
            Some(180.0)
        ),
        None,
        "a non-looping session is not cut off before its own end"
    );
    assert_eq!(
        native_audio_pass_end(PinEndOfFile::Loop, false, true, Some(180.0), Some(180.0)),
        Some(PinPassEnd::Wrap),
        "a session begun once under Loop fired ENDED and asks the tick to begin it again"
    );
    assert_eq!(
        native_audio_pass_end(PinEndOfFile::Loop, true, true, Some(180.0), Some(180.0)),
        None,
        "a looping session under Loop wraps itself; the clock at its seam is not a pass end"
    );
}

/// `a_sound_has_gone_round(position, from, duration)` = `position + A_PASS_END_MARGIN < from`
/// (native clock wrapped to 0) OR `position >= duration - A_PASS_END_SEAM` (0.05 s; app-clock
/// player held at length).
#[test]
fn a_sound_has_gone_round_at_its_end_or_a_clock_that_fell_back() {
    assert!(
        a_sound_has_gone_round(179.99, 4.0, 180.0),
        "a clock standing at the end of the file has finished the pass"
    );
    assert!(
        a_sound_has_gone_round(0.2, 30.0, 180.0),
        "and the engine's clock wraps back to the beginning of the file rather than being held at its end"
    );
    assert!(
        !a_sound_has_gone_round(90.0, 4.0, 180.0),
        "mid-file is mid-pass, whatever the sound was taken up at"
    );
}

/// A take-up pass-end debt (`OwedEnd { path, from }`, `A_PASS_END_IS_OWED`) records the seam
/// from which the tick applies the pin's `End of File` (`end_a_sound_a_pin_took_up`) without
/// restarting the player; `drop_the_owed_pass_end` clears it (fresh start, owner mismatch, seam
/// reached).
#[test]
fn a_sound_a_pin_takes_up_mid_pass_is_left_playing_and_owed_its_end() {
    let _room = the_room_to_itself();
    let path = PathBuf::from("the-sound-a-pin-takes-up.flac");
    stand_pin(Some(PinnedPreview {
        path: path.clone(),
        ..PinnedPreview::for_test()
    }));
    drop_the_owed_pass_end();

    // Hover 4 s into a 180 s sound taken up under pin rule Continue: seam owed.
    let played = 4.0;
    assert!(a_pass_end_is_owed(
        Player::Native,
        true,
        false,
        0.0,
        played,
        Some(180.0)
    ));
    owe_a_pass_end(&path, played);

    assert_eq!(
        owed_pass_end(),
        Some(OwedEnd {
            path: path.clone(),
            from: played,
        }),
        "the sound is owed the end of its pass, which is where the pin's rule is applied rather than by a player begun under it"
    );

    // The clock's high-water mark becomes the wrap baseline: a tick that missed the last 50 ms
    // still reads the wrap on the tick after it (`position + 0.5 < from`).
    note_the_owed_pass_end_position(&path, 179.94);
    assert_eq!(
        owed_pass_end(),
        Some(OwedEnd {
            path: path.clone(),
            from: 179.94,
        }),
        "the seam baseline is raised to the highest clock position seen"
    );
    note_the_owed_pass_end_position(&path, 0.02);
    assert_eq!(
        owed_pass_end().map(|owed| owed.from),
        Some(179.94),
        "a lower reading (the wrapped clock) never lowers the baseline"
    );
    assert!(
        a_sound_has_gone_round(0.02, 179.94, 180.0),
        "so the wrap reads as the pass end even though no tick sampled the file's last 50 ms"
    );

    // Fresh start supersedes the debt: a seek/resume/swap drops it.
    drop_the_owed_pass_end();
    assert!(
        owed_pass_end().is_none(),
        "a sound begun again owes nothing: the rule it was begun with is the one it ends by"
    );

    stand_pin(None);
}

/// `pin_what_is_on_screen` returns `None` while `awaiting_first_frame`: a media-engine video is
/// loaded before its first frame decodes and the window still holds the spinner at the wait's
/// own box, so pinning there would pin the spinner's corner instead of the laid-out box.
///
/// XREF: `src/ui/preview_window/video_playback.rs::FirstFrameWait`.
#[test]
fn a_video_waiting_for_its_first_frame_is_not_pinnable() {
    let show = Some(PreviewMessage::Show(
        PathBuf::from("listing/a film.mp4"),
        100,
        200,
        None,
    ));
    assert!(
        pin_what_is_on_screen(&show, None, true).is_none(),
        "a first frame still coming is a wait, not a preview to pin"
    );
}

/// `pin_screen_is_settled(media, engine_draws)` =
/// `engine_draws || media.is_some_and(|kind| !kind.is_loading())`.
///
/// For the three WebView kinds (`Vector`, `Fonts`, `Text` HTML; `engine_kind_of` in
/// `src/ui/preview_window/engine_render.rs`) the media slot is empty or holds `Loading`, so only
/// `engine_draws` (webview `showing_path` == file) settles them; asking media alone once left
/// the pin key dead over HTML with `Render HTML`, SVG documents and font specimens.
#[test]
fn what_is_on_screen_is_settled_by_the_engine_as_well_as_by_the_media() {
    // App-drawn kinds settle by their own non-loading media; Loading and None do not.
    assert!(pin_screen_is_settled(Some(MediaType::StaticImage), false));
    assert!(pin_screen_is_settled(Some(MediaType::Text), false));
    assert!(
        !pin_screen_is_settled(Some(MediaType::Loading), false),
        "a spinner is a promise rather than a preview"
    );
    assert!(
        !pin_screen_is_settled(None, false),
        "and nothing on screen is not a preview either"
    );

    // Engine-drawn page: engine_draws settles even with media None or Loading.
    assert!(
        pin_screen_is_settled(None, true),
        "a page the engine is showing is a preview, whatever the media slot says"
    );
    assert!(
        pin_screen_is_settled(Some(MediaType::Loading), true),
        "the spinner left behind by a page that has landed does not un-settle it"
    );
}

/// Test guard for `config.render_html` (`Text → Render HTML`), shared with
/// `src/ui/preview_window/tests/layout.rs` and `src/ui/preview_window/tests/pin_edges.rs`;
/// restores on drop. Process-wide
/// setting: tests that stand it hold the room lock (`the_room_to_itself`).
pub(super) struct RenderHtml(bool);

impl RenderHtml {
    pub(super) fn stood_at(asked: bool) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = config.render_html;
        config.render_html = asked;

        RenderHtml(was)
    }
}

impl Drop for RenderHtml {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.render_html = self.0;
        }
    }
}

/// An HTML page with `render_html` off is app-drawn text: `pinned_engine_media` returns `None`
/// so a pin keeps the hover's text frame instead of installing an engine kind with no engine
/// window behind it.
///
/// The switch is what makes the page the engine's, not the extension alone
/// (`HoverFacts::html_drawn_by_the_engine` / `webview_preview::draws` in
/// `src/ui/preview_window/engine_render.rs::engine_kind_of`).
#[test]
fn a_page_of_html_the_switch_leaves_as_markup_stays_a_page_of_text_in_a_pin() {
    // Room lock + switch: `Render HTML` is process-wide and must not leak between tests (see
    // `RenderHtml`).
    let _room = the_room_to_itself();
    let _switch = RenderHtml::stood_at(false);

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-keys");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a page nobody asked the engine to draw.html");
    std::fs::write(&path, "<!DOCTYPE html><p>raw</p>").expect("a written page");

    assert!(
        pinned_engine_media(&path).is_none(),
        "a page left as markup is drawn by this app, so the pin keeps the frame it was taken up on"
    );
}

/// A vector-kind file under a non-svg name routes to `Drawing::Replayed` (decided by name only,
/// `HoverFacts::svg_document`): the layout measures it with `vector_box` and the loader replays
/// it through the native Metafile job, so `pinned_engine_media` must return `None` (no engine
/// window is behind it).
///
/// Fixture: EMF bytes in a `.dat` file; `HoverFacts::read(path).routed_kind()` is
/// `Some(PreviewType::Vector)` from the bytes.
#[test]
fn a_drawing_under_a_name_no_vector_list_claims_is_replayed_in_a_pin() {
    let folder = std::env::temp_dir().join("rust-hover-preview-pin-keys");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a drawing under a name of its own.dat");

    // EMF header prefix: EMR_HEADER type 1 at 0..4, declared header size 88 at 4..8, ` EMF` at
    // 40..44, version 00 00 01 00 at 44..48 (see `is_enhanced_metafile` in
    // `src/formats/content_type/matchers.rs`).
    let mut metafile = vec![0x01, 0x00, 0x00, 0x00, 0x58, 0x00, 0x00, 0x00];
    metafile.resize(40, 0);
    metafile.extend_from_slice(b" EMF");
    metafile.extend_from_slice(&[0x00, 0x00, 0x01, 0x00]);
    std::fs::write(&path, &metafile).expect("a written drawing");

    assert_eq!(
        HoverFacts::read(&path).routed_kind(),
        Some(PreviewType::Vector),
        "the fixture is a drawing by its own bytes rather than by its name"
    );
    assert!(
        pinned_engine_media(&path).is_none(),
        "a drawing the drawing layer replays has no engine window to be given to a pin"
    );
}

/// Test guard installing a text page in `CURRENT_MEDIA` with `TEXT_PREVIEW_HOLDING` true and
/// restoring both on drop.
///
/// WHY both: `text_caret::command_move` asks `holds_a_page` (flag + non-empty `text_state.lines`)
/// and `page_has_focus` (`TextPreviewState::focused`), so key tests need the page and the
/// published flag.
struct PagePutBack {
    media: Option<MediaData>,
    holding: bool,
}

impl PagePutBack {
    /// Writes `text` to the temp dir and loads it through `load_text_preview` as a pin does;
    /// `scrollable_lines` is the document's own measured line count.
    fn put(text: &str, name: &str, width: u32, height: u32) -> Self {
        let media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let holding = TEXT_PREVIEW_HOLDING.swap(true, Ordering::AcqRel);

        let folder = std::env::temp_dir().join("rust-hover-preview-pin-keys");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join(name);
        std::fs::write(&path, text).expect("a written page");

        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = load_text_preview(
                &path,
                width,
                height,
                96,
                TEST_SCREEN_HEIGHT,
                current_text_options(),
            );
        }

        Self { media, holding }
    }
}

impl Drop for PagePutBack {
    fn drop(&mut self) {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = self.media.take();
        }
        TEXT_PREVIEW_HOLDING.store(self.holding, Ordering::Release);
    }
}

/// A pinned text page answers its caret keys (`text_caret::command_move` returns `Some`), which
/// `pin_command_request` consumes before the folder walk; the same keys walk the folder for a
/// pin with no page or an unfocused page.
#[test]
fn a_pin_holding_a_page_answers_the_keys_the_page_owns() {
    let _room = the_room_to_itself();
    a_pin_awaiting_a_press();

    // Mapping from `pinned_key_command`: CaretUp/Down, PageBack/On, PageTop/Bottom; Left/Right
    // remain walk keys.
    assert_eq!(
        pinned_key_command(VK_UP.0 as i32),
        Some(PinCommand::CaretUp),
        "an up arrow is the page's caret"
    );
    assert_eq!(
        pinned_key_command(VK_DOWN.0 as i32),
        Some(PinCommand::CaretDown),
        "and so is a down arrow"
    );
    assert_eq!(
        pinned_key_command(VK_PRIOR.0 as i32),
        Some(PinCommand::PageBack)
    );
    assert_eq!(
        pinned_key_command(VK_NEXT.0 as i32),
        Some(PinCommand::PageOn)
    );
    assert_eq!(
        pinned_key_command(VK_HOME.0 as i32),
        Some(PinCommand::PageTop)
    );
    assert_eq!(
        pinned_key_command(VK_END.0 as i32),
        Some(PinCommand::PageBottom)
    );
    assert_eq!(
        pinned_key_command(VK_LEFT.0 as i32),
        Some(PinCommand::Previous),
        "the two the page does not share still walk the folder"
    );
    assert_eq!(
        pinned_key_command(VK_RIGHT.0 as i32),
        Some(PinCommand::Next)
    );
    // Held page keys repeat: repeat suppression covers only PinKey/TogglePlayback/PlayRow.
    assert_eq!(
        pinned_key_down_command(VK_NEXT.0 as i32, KEY_REPEAT),
        Some(PinCommand::PageOn),
        "a held page key keeps turning the page"
    );

    // 40 lines in a 240x80 box: `visible_lines` > 1 and `max_first_line()` > `visible_lines`.
    let _page = PagePutBack::put(
        &(0..40).map(|n| format!("line {n}\n")).collect::<String>(),
        "a-page-of-forty-lines.txt",
        240,
        80,
    );
    let (box_lines, reachable) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().and_then(|media| {
                media
                    .text_state
                    .as_ref()
                    .map(|state| (state.visible_lines, state.max_first_line()))
            })
        })
        .expect("a pinned page keeps state");

    assert!(
        box_lines > 1 && reachable > box_lines,
        "the page is longer than the box, so there is somewhere for its keys to take it"
    );

    // Caret keys while focused: `command_move` notes a move; Home/End -> LineStart/LineEnd
    // (Ctrl -> DocumentStart/DocumentEnd); PgUp/PgDn -> ScreenUp/ScreenDown(visible_lines). A page
    // loads unfocused (`page_has_focus` false), so the press into the text comes first; until
    // then its keys stay the folder's.
    assert_eq!(
        text_caret::command_move(PinCommand::CaretDown),
        None,
        "a page nobody has pressed into answers none of its keys"
    );
    assert!(
        begin_text_selection(25, 10),
        "a press on the page's own text is the page's to answer"
    );
    for command in [
        PinCommand::PageOn,
        PinCommand::PageBack,
        PinCommand::PageTop,
        PinCommand::PageBottom,
        PinCommand::CaretUp,
        PinCommand::CaretDown,
        PinCommand::Previous,
        PinCommand::Next,
    ] {
        assert_eq!(
            text_caret::command_move(command),
            Some(()),
            "{command:?} is the page's own while the pin holds one"
        );
    }

    // No text_state: `command_move` -> None, so `pin_command_request` falls back to the folder
    // walk.
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(media) = slot.as_mut() {
            media.text_state = None;
        }
    }
    for command in [
        PinCommand::PageOn,
        PinCommand::PageBack,
        PinCommand::PageTop,
        PinCommand::CaretUp,
    ] {
        assert_eq!(
            text_caret::command_move(command),
            None,
            "{command:?} is the walk's to a pin with no page in it"
        );
    }

    stand_pin(None);
}

/// `text_caret::command_move` only notes a `CaretMove` on `TextPreviewState::pending_caret`; the
/// tick's `text_caret::settle` reads the document, applies the moves and scrolls/repaints.
///
/// WHY split: window procedures must not read or paint the document; scrolling happens only when
/// `TextPreviewState::scroll_to_show` returns `Some` (caret off the visible rows), so a move
/// inside the screenful repaints without scrolling.
#[test]
fn a_page_key_writes_its_move_down_and_the_page_is_scrolled_only_to_show_the_caret() {
    let _room = the_room_to_itself();
    // Pinned pages carry `TextPreviewState` only in full mode (`current_text_options` sets
    // `full_mode = pinned()`); `a_pin_awaiting_a_press` stands the pin this test needs.
    a_pin_awaiting_a_press();
    let _page = PagePutBack::put(
        &(0..40).map(|n| format!("line {n}\n")).collect::<String>(),
        "a-page-a-caret-walks.txt",
        240,
        80,
    );

    let queued = || {
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media
                    .as_ref()
                    .and_then(|media| media.text_state.as_ref())
                    .map(|state| state.pending_caret.len())
            })
            .unwrap_or(0)
    };

    assert_eq!(
        queued(),
        0,
        "a page nobody has pressed a key over has no move in hand"
    );
    // A press sets the caret and focuses the page (`text_selection::begin_text_selection`),
    // queuing no move.
    assert!(begin_text_selection(25, 10), "a press on the page's text");
    assert_eq!(queued(), 0, "and the press queued no move");
    assert_eq!(
        text_caret::command_move(PinCommand::CaretDown),
        Some(()),
        "a down arrow is the page's own"
    );
    assert_eq!(
        queued(),
        1,
        "and what it did was write the move down for the tick"
    );
    assert_eq!(
        text_caret::command_move(PinCommand::PageBottom),
        Some(()),
        "so is the last screenful"
    );
    assert_eq!(queued(), 2, "and it is written down beside the first");

    // `scroll_to_show` returns None for a caret already on the visible rows, Some for one past
    // them.
    let (inside, past) = {
        let Ok(media) = CURRENT_MEDIA.lock() else {
            panic!("the media lock")
        };
        let state = media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .expect("a pinned page keeps state");
        (
            state.scroll_to_show((state.first_line + 1, 0)),
            state.scroll_to_show((state.first_line + state.visible_lines, 0)),
        )
    };
    assert_eq!(
        inside, None,
        "a caret already on the page draws no scroll at all"
    );
    assert!(
        past.is_some(),
        "and one past the last row takes the page just far enough to show it"
    );
}

/// A hook-swallowed caret key for a pinned page increments `pin_key_counted()` and signals
/// `preview_channel_event()`, waking the loop instead of letting it wait out `STATIC_PIN_WAIT_MS`
/// (50 ms, rounded up by the 15.6 ms timer tick to ~62 ms measured).
///
/// WHY the signal: the key is swallowed so no window message reaches the loop; the count alone
/// would only be read at the end of the loop's wait.
#[test]
fn a_caret_key_the_hook_answers_is_counted_and_wakes_the_loop() {
    let _room = the_room_to_itself();

    // Ownership is matched against `GetForegroundWindow` (`pin_owns_caret`); with no foreground
    // window there is nothing for the hook to own.
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.0.is_null() {
        return;
    }
    crate::app::seam::publish_pin_key_owner(foreground.0 as u64, 0);
    crate::app::seam::publish_find_bar_up(false);

    // Process-wide count and signal: clear both so leftovers from sibling tests cannot satisfy
    // the assertions.
    let _ = crate::app::seam::take_pin_key_presses();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }
    let counted = crate::app::seam::pin_key_counted();

    // Low-level hook lParam is a KBDLLHOOKSTRUCT*; vkCode 0x28 = VK_DOWN (CaretDown).
    let event = KBDLLHOOKSTRUCT {
        vkCode: 0x28,
        scanCode: 0,
        flags: KBDLLHOOKSTRUCT_FLAGS(0),
        time: 0,
        dwExtraInfo: 0,
    };

    let answer = unsafe {
        crate::shell::key_input::key_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_KEYDOWN as usize),
            LPARAM(&event as *const KBDLLHOOKSTRUCT as isize),
        )
    };

    assert_eq!(
        answer,
        LRESULT(1),
        "a caret key with the pin in front is the pin's, and is swallowed rather than passed on"
    );
    assert_eq!(
        crate::app::seam::pin_key_counted(),
        counted + 1,
        "and it is counted for the loop"
    );
    assert!(
        crate::app::seam::take_pin_key_presses().contains(&7),
        "as the command the page's caret answers, which is what the loop drains"
    );

    unsafe {
        assert_eq!(
            WaitForSingleObject(preview_channel_event(), 0),
            WAIT_OBJECT_0,
            "and the wait that would have read the count 62 ms later is ended by the key itself"
        );
    }

    crate::app::seam::publish_pin_key_owner(0, 0);
}

/// `take_the_cold_pins_file` destructively takes the hook's published pointer file
/// (`crate::app::seam::take_the_pointer_file`): `Some` once per press, `None` when nothing was
/// published or within the 20 ms press-debounce window (`A_COLD_PIN_PRESS_IS_ANSWERED_FOR`).
#[test]
fn a_press_with_nothing_on_screen_takes_the_file_under_the_hand_once() {
    let _room = the_room_to_itself();

    // Nothing published -> None; a published path is returned once.
    crate::app::seam::publish_the_pointer_file(None);
    assert_eq!(
        take_the_cold_pins_file(),
        None,
        "a press with no file under it is still nothing at all"
    );

    let path = PathBuf::from("a-file-under-the-hand.png");
    crate::app::seam::publish_the_pointer_file(Some(&path));
    assert_eq!(
        take_the_cold_pins_file().as_deref(),
        Some(path.as_path()),
        "the hook's own answer is the file the pin comes up on"
    );
    assert_eq!(
        take_the_cold_pins_file(),
        None,
        "and once: the same press is not two pins"
    );
}

/// `a_cold_pins_file_is_owed` classifies a cold press before any window exists:
/// `ColdPinOwed::TheFile` (box in hand -> build), `TheBox` (measure/video probe/engine page
/// pending -> wait, no window) or `Nothing` (measured `None`, or paging with no render request
/// taken).
///
/// `waiting` records the awaited path for every non-`TheFile` outcome (and is cleared for
/// `TheFile` / measured `None`). Engine-page detection (`page_is_on_the_way`) depends on the
/// machine's render tier, so the document case is asserted against that predicate.
#[test]
fn a_cold_pin_is_the_load_the_wait_or_nothing_by_what_the_file_owes() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // Folder with measured None (no dimensions for a directory): Nothing, waiting cleared.
    let mut waiting = None;
    assert_eq!(
        a_cold_pins_file_is_owed(&folder, 1, (1920, 1080), None, &mut waiting),
        ColdPinOwed::Nothing,
        "a folder is a press on something nothing can show: no window and no cross"
    );
    assert_eq!(waiting, None, "and nothing is waited on for it");

    // Unknown kind with unremarkable bytes: `media_dimensions_of_kind` yields None -> the same
    // Nothing.
    let unknown = folder.join("a-file-no-kind-previews.zzz");
    std::fs::write(&unknown, b"nothing any reader of this app's knows").expect("a written file");
    assert_eq!(
        a_cold_pins_file_is_owed(&unknown, 1, (1920, 1080), None, &mut waiting),
        ColdPinOwed::Nothing,
        "and a file no kind previews is the same press"
    );

    // Measure in flight (`begin_measure` -> `measure_waiting` true): TheBox even with a measured
    // box provided; `waiting` records the path replayed on `PreviewMessage::MeasureProbed`.
    let page = folder.join("a-page.txt");
    std::fs::write(&page, b"a page of text").expect("a written file");
    assert!(begin_measure(&page), "a read of the file is started");
    assert_eq!(
        a_cold_pins_file_is_owed(&page, 5, (1920, 1080), Some((600, 800)), &mut waiting),
        ColdPinOwed::TheBox,
        "a file whose box a read still owes is the wait"
    );
    assert_eq!(
        waiting.as_deref(),
        Some(page.as_path()),
        "and the file being waited on is written down, so the answer can find it again"
    );
    end_measure(&page);

    // Document: TheBox when `page_is_on_the_way` (engine page owed), else Nothing when the
    // machine has no render tier to ask.
    let document = folder.join("a-document.docx");
    std::fs::write(&document, b"PK\x03\x04").expect("a written file");
    let expected = if page_is_on_the_way(&document) {
        ColdPinOwed::TheBox
    } else {
        ColdPinOwed::Nothing
    };
    assert_eq!(
        a_cold_pins_file_is_owed(&document, 7, (1920, 1080), Some((600, 800)), &mut waiting),
        expected,
        "a document is the wait for the page an engine owes it, and nothing where this machine has no tier"
    );

    // Unprobed film: `video_probe_due` true -> TheBox; this call starts the probe
    // (`spawn_video_probe`), since a cold press has no hover to have started one.
    let film = folder.join("a-film-nothing-probed.mp4");
    std::fs::write(&film, b"a file no probe has seen").expect("a written file");
    assert!(
        cached_video_geometry(&film).is_none(),
        "nothing has probed this film"
    );
    assert_eq!(
        a_cold_pins_file_is_owed(&film, 3, (1920, 1080), Some((640, 360)), &mut waiting),
        ColdPinOwed::TheBox,
        "an unprobed film is the wait for the shape its probe answers with"
    );

    // Cached `ProbedGeometry::Measured`: `video_probe_due` false -> TheFile; the player starts
    // with the swap (`swap_pinned_media`).
    video_geometry_cache().insert(
        VideoGeometryKey {
            path: film.clone(),
            version: file_version(&film),
        },
        ProbedGeometry::Measured(VideoGeometry {
            width: 640,
            height: 360,
            frame_width: 640,
            frame_height: 360,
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
        a_cold_pins_file_is_owed(&film, 3, (1920, 1080), Some((640, 360)), &mut waiting),
        ColdPinOwed::TheFile,
        "a measured film is loaded, and the player comes with the swap"
    );
    assert_eq!(waiting, None, "and nothing is waited on for it");

    // Player route stood in: engine choice Ffmpeg (fallback off), ffplay available, mpv
    // unavailable -> `video_route` = Ffplay -> `pinned_player_is_coming` true.
    stand_ffplay_in(Some(true));
    stand_mpv_in(Some(false));
    stand_video_engine_in(Some((VideoEngine::Ffmpeg, false)));
    assert!(
        pinned_player_is_coming(MediaType::Video, &film),
        "a cold pin of a film the route hands to FFmpeg's player begins one, as a swap does"
    );
    stand_video_engine_in(None);
    stand_ffplay_in(None);
    stand_mpv_in(None);

    let _ = std::fs::remove_dir_all(&folder);
}

/// `pin_request_path` reads `PreviewMessage::Pin`'s path; `show_path` returns `None` for `Pin`
/// (it only reads `Show`/`ShowKeyboard`). Pin-request matches must use `pin_request_path`.
#[test]
fn a_pin_request_names_its_file_where_a_show_names_its() {
    let path = PathBuf::from("a-file.png");
    let pin = PreviewMessage::Pin {
        path: path.clone(),
        rect: (0, 0, 10, 10),
        arriving: true,
    };
    assert_eq!(pin_request_path(&pin), Some(&path));
    assert_eq!(
        show_path(&pin),
        None,
        "and a pin is no show: nothing may ask for a Pin's file through show_path"
    );
    assert_eq!(
        pin_request_path(&PreviewMessage::Show(path.clone(), 0, 0, None)),
        None
    );
}

/// `create_loading_media_of_kind(width, height, Some(kind))` composites the spinner arc over an
/// opaque BGRA fill and forces alpha 255, so the pin window shown at the press never reveals the
/// backdrop (checkerboard) while the real load runs.
#[test]
fn a_cold_pins_stand_in_is_opaque_so_no_backdrop_shows_through_it() {
    let media = create_loading_media_of_kind(320, 240, Some(MediaType::StaticImage));
    let frame = &media.frames[0];
    assert!(
        frame
            .pixels
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel[3] == 255),
        "every pixel of the stand-in is opaque: no backdrop can show through it"
    );
    assert!(
        frame
            .pixels
            .as_chunks::<4>()
            .0
            .iter()
            .any(|pixel| pixel[0] > 200),
        "and the arc is in it, bright over the fill"
    );
}

/// Cold pins have no hover-measured box; `a_cold_pins_box` lays the file out by the pin's own
/// rule: `pinned_room` minus the pin's chrome, fitted by `pin_update_box` at
/// `effective_preview_scale_of` (`src/ui/preview_window/preview_scale.rs`), centred in the room.
///
/// Picture at `Scaling → Image 100%` -> its own 400x300 size, not the 36 px hover wait box
/// (`WAITING_BOX`, `src/readers/office_preview.rs`); a larger picture is fitted down into the
/// room.
#[test]
fn a_cold_pins_box_is_the_files_own_size_under_the_scaling_row() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin-box");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let picture = folder.join("a picture.png");
    image::RgbImage::new(400, 300)
        .save(&picture)
        .expect("a written PNG");

    // Hold the measured size where the off-thread measure would cache it (`hold_box`); a test
    // has no measure thread (`picture_box`).
    let shape = picture_dimensions(&picture).expect("the picture's own size");
    hold_box(
        &picture,
        &file_version(&picture),
        &MeasureScope::File,
        Some(shape),
    );

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = TEST_DPI;
    let _at_own_size = PictureScale::stood_at(PreviewScale::Percent(100));

    let box_ = a_cold_pins_box(&picture, shape, bounds, dpi);
    let wait = crate::readers::office_preview::WAITING_BOX as i32;

    assert_eq!(
        (box_.2 - box_.0, box_.3 - box_.1),
        (400, 300),
        "`Scaling → Image 100%` is the picture's own size, and never the spinner's {wait}x{wait} box"
    );
    assert_ne!(
        (box_.2 - box_.0, box_.3 - box_.1),
        (wait, wait),
        "a cold pin of a picture is not stood in the hover's wait"
    );

    // Room minus pin chrome; `pin_update_box` centres the fitted file in the room (a fresh cold
    // pin is placed by the display, not beside a pointer).
    let room = pinned_room(
        bounds,
        dpi,
        pin_transport_kind(Some(MediaType::StaticImage)),
        pin_overlay_chrome(Some(MediaType::StaticImage), false, true),
        pinned_caption_height(dpi, Some(MediaType::StaticImage)),
    );
    assert_eq!(
        ((box_.0 + box_.2) / 2, (box_.1 + box_.3) / 2),
        ((room.left + room.right) / 2, (room.top + room.bottom) / 2),
        "a cold pin stands in the middle of the room its chrome leaves rather than beside the hand"
    );

    // 4000x3000 exceeds the room: fitted inside it (aspect preserved by `pinned_media_box`).
    let huge = (4000u32, 3000u32);
    let fitted = a_cold_pins_box(&picture, huge, bounds, dpi);
    let (room_width, room_height) = room.room();
    assert!(
        (fitted.2 - fitted.0) <= room_width as i32 && (fitted.3 - fitted.1) <= room_height as i32,
        "the picture is fitted into the room: {}x{} of {room_width}x{room_height}",
        fitted.2 - fitted.0,
        fitted.3 - fitted.1
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// Cold text page and cold PDF are laid out at the share its `Scaling` row names: Text wraps
/// in `text_box_room` (`text_scale` of the display room; 75% = 3/4 of `Fit to Screen`), then
/// `pin_keeps_its_box` re-centres the fitted box; PDF uses `fit_reduced(ebook_scale)`, turning a
/// sub-100% share into `FitToScreenReduced(n)` (75% = 3/4 of the full-room fit height).
///
/// Both are the hover's own measurement functions; `a_cold_pins_box` reuses them.
#[test]
fn a_cold_page_is_laid_out_at_the_scaling_share_of_the_room() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin-page");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let page = folder.join("a page.txt");
    std::fs::write(&page, "word ".repeat(500)).expect("a written page");
    let document = folder.join("a page.pdf");
    std::fs::write(&document, b"%PDF-1.4 a page nothing has read").expect("a written document");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 800,
    };
    let dpi = TEST_DPI;
    let wait = crate::readers::office_preview::WAITING_BOX as i32;
    let quarter = |box_: ScreenRegion| (box_.2 - box_.0, box_.3 - box_.1);

    let at = |text: PreviewScale, ebook: PreviewScale| {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        config.text_scale = text;
        config.ebook_scale = ebook;
    };

    let text_room = pinned_room(
        bounds,
        dpi,
        pin_transport_kind(Some(MediaType::Text)),
        pin_overlay_chrome(Some(MediaType::Text), false, true),
        pinned_caption_height(dpi, Some(MediaType::Text)),
    );

    // Measure answer at each share (`text_box_room`), passed as the shape to lay out at the pin
    // room.
    at(PreviewScale::FitToScreen, PreviewScale::FitToScreen);
    let fit_shape = text_box_room(bounds);
    let fit = a_cold_pins_box(&page, fit_shape, bounds, dpi);

    at(PreviewScale::Percent(75), PreviewScale::Percent(75));
    let three_shape = text_box_room(bounds);
    let three_quarters = a_cold_pins_box(&page, three_shape, bounds, dpi);

    assert_eq!(
        three_shape,
        (fit_shape.0 * 3 / 4, fit_shape.1 * 3 / 4),
        "`By Screen 75%` measures a page in three quarters of the room `Fit to Screen` gives it"
    );

    // Text keeps its own box (`pin_keeps_its_box`): the wrapped shape fits the pin's room height
    // (display less chrome) rather than the hover's pointer wedge.
    let (room_width, room_height) = text_room.room();
    assert!(
        quarter(fit).1 == room_height as i32 && quarter(fit).0 <= room_width as i32,
        "a cold pin of a text page fills the room the pin has ({room_width}x{room_height}) rather than \
         standing in the wedge beside a hand: {:?}",
        quarter(fit)
    );
    assert_eq!(
        quarter(three_quarters),
        (three_shape.0 as i32, three_shape.1 as i32),
        "and at `By Screen 75%` the page is the smaller box its measure wrapped: {:?}",
        quarter(three_quarters)
    );
    assert_ne!(
        quarter(three_quarters),
        (wait, wait),
        "and never the spinner's box"
    );

    // PDF: `fit_reduced(ebook_scale)` at 75% -> `FitToScreenReduced(75)`: fit height is 3/4 of the
    // full-room fit.
    let pdf_shape = (600u32, 800u32);
    at(PreviewScale::FitToScreen, PreviewScale::FitToScreen);
    let pdf_fit = a_cold_pins_box(&document, pdf_shape, bounds, dpi);
    at(PreviewScale::FitToScreen, PreviewScale::Percent(75));
    let pdf_three_quarters = a_cold_pins_box(&document, pdf_shape, bounds, dpi);

    let document_is_full = the_take_ups_document_mode();
    let room = pinned_room(
        bounds,
        dpi,
        pin_transport_kind(Some(MediaType::Pdf)),
        pin_overlay_chrome(Some(MediaType::Pdf), false, document_is_full),
        pinned_caption_height(dpi, Some(MediaType::Pdf)),
    );
    assert_eq!(
        quarter(pdf_fit).1,
        room.bottom - room.top,
        "a PDF at `Fit to Screen` is fitted to the whole height of the display's room"
    );
    assert!(
        (quarter(pdf_three_quarters).1 - quarter(pdf_fit).1 * 3 / 4).abs() <= 1,
        "and at `By Screen 75%` it is three quarters of that: {} of {}",
        quarter(pdf_three_quarters).1,
        quarter(pdf_fit).1
    );
    assert_ne!(
        quarter(pdf_fit),
        (wait, wait),
        "and never the spinner's box"
    );

    at(
        crate::config::config::DEFAULT_TEXT_SCALE,
        crate::config::config::DEFAULT_EBOOK_SCALE,
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// Cold pin of a PDF in Preview Mode (`pdf_full_mode` off / `pinned_document_starts_full`
/// false): `the_take_ups_document_mode()` is false, so `pin_overlay_chrome` overlays the chrome
/// and the whole display is the page's room; the page keeps its 3:4 shape, centred in the
/// display.
#[test]
fn a_cold_preview_mode_pdf_pin_is_boxed_as_a_shaped_page() {
    let _room = the_room_to_itself();
    let _reader = PdfFullMode::stood_at(false);
    clear_the_next_pins_document_mode();
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin-preview-pdf");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let document = folder.join("a page.pdf");
    std::fs::write(&document, b"%PDF-1.4 a page nothing has read").expect("a written document");

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1000,
        bottom: 800,
    };
    let dpi = TEST_DPI;
    let shape = (600u32, 800u32);
    let box_ = a_cold_pins_box(&document, shape, bounds, dpi);
    let (width, height) = (box_.2 - box_.0, box_.3 - box_.1);

    assert!(
        pin_overlay_chrome(Some(MediaType::Pdf), false, the_take_ups_document_mode()),
        "a Preview Mode PDF draws the single raster page with its chrome over it"
    );
    let ratio = width as f64 / height as f64;
    let page = shape.0 as f64 / shape.1 as f64;
    assert!(
        (ratio - page).abs() < 0.01,
        "the page keeps its own shape: {width}x{height} of {}x{}",
        shape.0,
        shape.1
    );
    assert_eq!(
        ((box_.0 + box_.2) / 2, (box_.1 + box_.3) / 2),
        ((bounds.left + bounds.right) / 2, (bounds.top + bounds.bottom) / 2),
        "the page stands in the middle of the whole display's room, with no caption band taken off it"
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// Unprobed film: `a_cold_pins_file_is_owed` returns `TheBox` and records `waiting`; even given
/// the 36x36 spinner box as `measured`, `a_cold_pins_shape` returns `None` for `TheBox`, so no
/// window is raised until the probe answers.
#[test]
fn a_cold_film_nothing_has_probed_raises_no_window_and_asks_for_the_probe() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin-film");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let film = folder.join("a film nothing probed.mp4");
    std::fs::write(&film, b"a file no probe has seen").expect("a written file");

    let mut waiting = None;
    let wait = Some((
        crate::readers::office_preview::WAITING_BOX,
        crate::readers::office_preview::WAITING_BOX,
    ));
    let owed = a_cold_pins_file_is_owed(&film, 3, (1920, 1080), wait, &mut waiting);

    assert_eq!(
        owed,
        ColdPinOwed::TheBox,
        "a film nothing has probed owes the box its probe answers with"
    );
    assert_eq!(
        waiting.as_deref(),
        Some(film.as_path()),
        "and the file the loop watches for the answer is written down"
    );
    assert_eq!(
        a_cold_pins_shape(wait, owed),
        None,
        "so the spinner's box raises no window: the pin comes up where the probe answers"
    );

    stand_pin(previous_pin);
    let _ = std::fs::remove_dir_all(&folder);
}

/// A refused cold take-up clears the one-shot document mode a repin noted (`PIN_FULL_MODE_NEXT`):
/// `take_up_a_cold_pin` returns at its shape check before `begin_a_take_up` consumes the note,
/// and the loop's `PinCold` arm clears on its own refusal too.
///
/// The arms are inline in the loop, so this test drives the helper sequence: note -> refusal
/// shape check -> clear -> `begin_a_take_up` reads the setting instead of the stale note.
#[test]
fn a_cold_pin_refused_for_want_of_a_shape_gives_back_the_noted_mode() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let _full = PdfFullMode::stood_at(false);
    clear_the_next_pins_document_mode();

    note_the_next_pins_document_mode(true);
    assert!(
        the_next_take_ups_document_mode(),
        "the repin's noted mode stands for the take-up the deadline fallback asks for"
    );
    assert_eq!(
        a_cold_pins_shape(None, ColdPinOwed::TheBox),
        None,
        "and the file owing its box raises no window: the cold take-up refuses here"
    );

    // Refusal-road clear (see `take_up_a_cold_pin` and the `PinCold` arm in
    // `src/ui/preview_window/event_loop.rs`).
    clear_the_next_pins_document_mode();

    assert!(
        !the_next_take_ups_document_mode(),
        "and the noted mode is given back, so the next pin reads the setting (off here)"
    );
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and an ordinary take-up after the refusal starts as the page the setting names"
    );

    stand_pin(previous_pin);
}

/// `a_cold_press_raises_a_window() == !pinned()`: a press raises a cold window only when no pin
/// is up. A standing pin or a collapsed bubble is the one window the press is about; a cold
/// take-up would build a second window over it.
#[test]
fn a_cold_press_raises_no_second_window_over_one_that_is_up() {
    let _room = the_room_to_itself();

    // Pin state is process-wide: put down whatever sibling tests left.
    stand_pin(None);
    assert!(
        a_cold_press_raises_a_window(),
        "with nothing pinned, a press is the pin arriving on the file under the hand"
    );

    let mut pin = PinnedPreview::for_test();
    pin.collapsed = true;
    stand_pin(Some(pin));
    assert!(
        !a_cold_press_raises_a_window(),
        "a pin put away as its bubble is still the window the press is about"
    );

    stand_pin(Some(PinnedPreview::for_test()));
    assert!(
        !a_cold_press_raises_a_window(),
        "and a pin standing is owed the answer every press over it gets, not a second window"
    );

    stand_pin(None);
    assert!(
        a_cold_press_raises_a_window(),
        "and the take-up is the next press's once the window has gone"
    );
}

/// `owed_promotion_fallback_due(elapsed, grace_clear)` = `elapsed > OWED_PROMOTION_HARD_DEADLINE`
/// (60 s, whatever still waits) OR `elapsed > OWED_PROMOTION_GRACE` (750 ms) && `grace_clear`
/// (nothing waiting).
///
/// WHY the hard deadline: a wedged load/measure/page state would otherwise keep the owed ask
/// gating every later press. The deadline exceeds `OFFICE_RENDER_WAIT_SECS` (25 s), so a slow
/// conversion still promotes off its own frame.
#[test]
fn an_owed_promotion_falls_back_at_its_deadline_whatever_still_says_waiting() {
    assert!(
        !owed_promotion_fallback_due(Duration::ZERO, true),
        "nothing is owed a fallback the instant it is asked for"
    );
    assert!(
        !owed_promotion_fallback_due(OWED_PROMOTION_GRACE, true),
        "the grace itself is waited out in full"
    );
    assert!(
        owed_promotion_fallback_due(OWED_PROMOTION_GRACE + Duration::from_millis(1), true),
        "past the grace with nothing waiting, the fallback is taken"
    );
    assert!(
        !owed_promotion_fallback_due(OWED_PROMOTION_GRACE + Duration::from_millis(1), false),
        "past the grace with a wait still running, the hover is still waited for"
    );
    assert!(
        owed_promotion_fallback_due(
            OWED_PROMOTION_HARD_DEADLINE + Duration::from_millis(1),
            false
        ),
        "past the hard deadline the fallback is taken whatever still says waiting"
    );
    assert!(
        OWED_PROMOTION_HARD_DEADLINE > Duration::from_secs(OFFICE_RENDER_WAIT_SECS),
        "the deadline stays clear of the longest wait a hover is legitimately given"
    );
}

/// `supersede_owed_promotions` takes both owed asks (`cold_promote_owed`, `repin_owed`) and
/// returns whether either was `Some`.
///
/// WHY: a fresh press must not be spent on a stale ask left from a mode switch or close;
/// leaving its gate standing would eat this press and later ones.
#[test]
fn a_fresh_press_supersedes_an_owed_promotion_of_either_road() {
    let path = PathBuf::from("listing/a document.docx");
    let mut cold_promote_owed = Some((path.clone(), Instant::now()));
    let mut repin_owed = Some((path.clone(), Instant::now(), false));

    assert!(
        supersede_owed_promotions(&mut cold_promote_owed, &mut repin_owed),
        "a press arriving under an owed promotion supersedes it"
    );
    assert_eq!(cold_promote_owed, None, "and the cold ask is let go");
    assert_eq!(repin_owed, None, "and the repin ask is let go with it");
    assert!(
        !supersede_owed_promotions(&mut cold_promote_owed, &mut repin_owed),
        "and a press arriving under no ask supersedes nothing"
    );

    let mut repin_only = Some((path, Instant::now(), true));
    assert!(
        supersede_owed_promotions(&mut cold_promote_owed, &mut repin_only),
        "a repin owed alone is superseded too"
    );
    assert_eq!(repin_only, None);
}

/// Gate table for a cold press with nothing on screen: `Both` with the hover gate off and pin
/// gate on answers `pin_gate_allows`/`cold_pin_gate_allows`/`hover_gate_allows` exactly as
/// `PinOnly` does; both gates on allows press + hover; pin gate off refuses; `HoverPromotion`
/// allows the pin gate but refuses a cold pin; `HoverOnly` refuses both.
///
/// The loop's road split is
/// `a_cold_press_raises_a_synthetic_hover(shown, path) == shown != Some(path)`
/// (`src/ui/preview_window/event_loop.rs`), so only an unsettled hover differs.
#[test]
fn a_cold_press_with_nothing_on_screen_takes_the_synthetic_road_in_every_mode() {
    use crate::config::config::{PreviewMode, ToggleKeyTarget};

    let case = |mode: PreviewMode,
                target: ToggleKeyTarget,
                preview_enabled: bool,
                pin_enabled: bool| AppConfig {
        preview_mode: mode,
        toggle_key_target: target,
        preview_enabled,
        pin_enabled,
        ..AppConfig::default()
    };

    // Both + hover gate off + pin gate on: each toggle target matches PinOnly's invoking gates.
    for target in [
        ToggleKeyTarget::Both,
        ToggleKeyTarget::HoverOnly,
        ToggleKeyTarget::PinOnly,
    ] {
        let both_hover_off = case(PreviewMode::Both, target, false, true);
        assert!(
            both_hover_off.pin_gate_allows() && both_hover_off.cold_pin_gate_allows(),
            "Both + target {target:?} with the hover gate off still allows a cold pin"
        );
        assert!(
            !both_hover_off.hover_gate_allows(),
            "and its hover gate is off"
        );
    }

    let both_hover_off = case(PreviewMode::Both, ToggleKeyTarget::HoverOnly, false, true);
    let pin_only = case(
        PreviewMode::PinOnly,
        ToggleKeyTarget::HoverOnly,
        false,
        true,
    );
    assert_eq!(
        (
            both_hover_off.pin_gate_allows(),
            both_hover_off.cold_pin_gate_allows(),
            both_hover_off.hover_gate_allows(),
        ),
        (
            pin_only.pin_gate_allows(),
            pin_only.cold_pin_gate_allows(),
            pin_only.hover_gate_allows(),
        ),
        "Both with the hover gate off answers the press's gates exactly as PinOnly does, \
         so the press reaches the one synthetic-hover call site the same way"
    );

    // Both default (both gates on): press and hover allowed.
    let both_on = AppConfig::default();
    assert!(
        both_on.pin_gate_allows() && both_on.cold_pin_gate_allows() && both_on.hover_gate_allows(),
        "with both gates on both modes allow the press and its hover"
    );

    // Both with pin gate off: no pin, hover gate regardless.
    for preview_enabled in [true, false] {
        let both_pin_off = case(
            PreviewMode::Both,
            ToggleKeyTarget::HoverOnly,
            preview_enabled,
            false,
        );
        assert!(
            !both_pin_off.pin_gate_allows() && !both_pin_off.cold_pin_gate_allows(),
            "with the pin gate off — preview on {preview_enabled} — nothing is raised"
        );
    }

    // PinOnly + pin gate on: cold pin allowed; hover gate refused by mode.
    for preview_enabled in [true, false] {
        let pin_only = case(
            PreviewMode::PinOnly,
            ToggleKeyTarget::HoverOnly,
            preview_enabled,
            true,
        );
        assert!(
            pin_only.pin_gate_allows() && pin_only.cold_pin_gate_allows(),
            "PinOnly with the pin gate on (preview on {preview_enabled}) allows a cold pin"
        );
        assert!(
            !pin_only.hover_gate_allows(),
            "while the mode itself refuses a hover"
        );
    }

    // PinOnly + pin gate off: no pin.
    let pin_only_off = case(
        PreviewMode::PinOnly,
        ToggleKeyTarget::HoverOnly,
        false,
        false,
    );
    assert!(
        !pin_only_off.pin_gate_allows() && !pin_only_off.cold_pin_gate_allows(),
        "PinOnly with the pin gate off allows no pin"
    );

    // HoverPromotion: pin gate allows promoting a live hover; cold pin refused.
    let hover_promotion = case(
        PreviewMode::HoverPromotion,
        ToggleKeyTarget::HoverOnly,
        true,
        true,
    );
    assert!(
        hover_promotion.pin_gate_allows() && !hover_promotion.cold_pin_gate_allows(),
        "HoverPromotion keeps the pin gate for a hover on screen but refuses a cold pin"
    );

    // HoverOnly: neither gate allows a pin press.
    let hover_only = case(
        PreviewMode::HoverOnly,
        ToggleKeyTarget::HoverOnly,
        true,
        true,
    );
    assert!(
        !hover_only.pin_gate_allows() && !hover_only.cold_pin_gate_allows(),
        "HoverOnly allows no pin press"
    );
}

/// `Out of Focus → Close` closes a normal pin only on the focus-loss edge
/// (`a_pin_lost_the_focus` = reach && pinned && !collapsed && was_in_focus && !is_in_focus) and
/// only when `a_pin_may_close_out_of_focus` allows the pin (close setting on, not detached,
/// always-on-top only with `Affect Always On Top`).
///
/// A pin that never held focus is not closed by focus loss; an outside press is the other rule
/// (`a_press_elsewhere_closes_the_pin`).
#[test]
fn only_close_closes_a_normal_pin_on_the_focus_it_just_lost() {
    // `a_pin_may_close_out_of_focus(close, detached, always_on_top, affect_always_on_top)`.
    assert!(a_pin_may_close_out_of_focus(true, false, false, false));
    assert!(a_pin_may_close_out_of_focus(true, false, true, true));
    assert!(!a_pin_may_close_out_of_focus(true, false, true, false));
    assert!(!a_pin_may_close_out_of_focus(true, true, false, true));
    assert!(!a_pin_may_close_out_of_focus(false, false, false, true));

    // Close + pinned + standing + focused last tick, not now: closes.
    assert!(a_pin_lost_the_focus(true, true, false, true, false));

    // Nothing: no close on focus loss.
    assert!(!a_pin_lost_the_focus(false, true, false, true, false));

    // Never held focus: focus loss does not close a pin taken up unfocused.
    assert!(!a_pin_lost_the_focus(true, true, false, false, false));

    // Still focused: stands.
    assert!(!a_pin_lost_the_focus(true, true, false, true, true));

    // Collapsed bubble: away on purpose, stands.
    assert!(!a_pin_lost_the_focus(true, true, true, true, false));

    // No pin: nothing to close.
    assert!(!a_pin_lost_the_focus(true, false, false, true, false));
}

/// `a_press_elsewhere_closes_the_pin(reaches, pinned, collapsed, pressed_elsewhere)` =
/// `reaches && pinned && !collapsed && pressed_elsewhere`: a press outside every window of this app
/// closes a normal pin whether or not it ever held focus.
///
/// `reaches` already carries the Close setting plus detached/always-on-top bounds
/// (`a_pin_may_close_out_of_focus`); the press count comes from the mouse hook
/// (`PRESSES_ELSEWHERE`).
#[test]
fn an_outside_press_closes_a_pin_that_never_held_the_focus() {
    // Close + pinned + standing + press outside: closes.
    assert!(a_press_elsewhere_closes_the_pin(true, true, false, true));

    // Not Close, or no press counted this tick: stands.
    assert!(!a_press_elsewhere_closes_the_pin(false, true, false, true));
    assert!(!a_press_elsewhere_closes_the_pin(true, true, false, false));

    // Collapsed bubble: stands.
    assert!(!a_press_elsewhere_closes_the_pin(true, true, true, true));

    // No pin: stands.
    assert!(!a_press_elsewhere_closes_the_pin(true, false, false, true));
}

/// `global_mode_reaches_the_pin(global_mode, detached, always_on_top, affect_always_on_top)` =
/// `global_mode && !detached && (!always_on_top || affect_always_on_top)`: shortcut modes reach
/// an unfocused pin only through this gate.
#[test]
fn global_mode_reaches_an_unfocused_pin_only_where_the_settings_allow() {
    // Plain pin, Global Mode on: reached.
    assert!(global_mode_reaches_the_pin(true, false, false, false));
    // Global Mode off: unfocused pin not reached.
    assert!(!global_mode_reaches_the_pin(false, false, false, true));
    // Always-on-top, Affect Always On Top off: not reached.
    assert!(!global_mode_reaches_the_pin(true, false, true, false));
    // Always-on-top, Affect Always On Top on: reached.
    assert!(global_mode_reaches_the_pin(true, false, true, true));
    // Detached window: never reached.
    assert!(!global_mode_reaches_the_pin(true, true, false, true));
    assert!(!global_mode_reaches_the_pin(true, true, true, true));
}

/// `shortcut_reaches_the_pin`: Global always reaches (subject to
/// `global_mode_reaches_the_pin`); ExplorerOnly needs `explorer_focused`; both obey
/// always-on-top (`Affect Always On Top`) and detached immunity.
#[test]
fn explorer_only_reaches_an_unfocused_pin_only_while_a_listing_is_in_front() {
    use crate::config::config::PinShortcutsMode;

    // Global reaches from anywhere; ExplorerOnly only with a listing in front (follow/item flags
    // ignored here).
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::Global,
        false,
        false,
        false,
        false,
        false,
        false
    ));
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::ExplorerOnly,
        true,
        false,
        false,
        false,
        false,
        false
    ));
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::ExplorerOnly,
        false,
        true,
        true,
        false,
        false,
        true
    ));

    // Always-on-top: reached only with Affect Always On Top.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::Global,
        false,
        true,
        true,
        false,
        true,
        false
    ));
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::Global,
        false,
        true,
        true,
        false,
        true,
        true
    ));
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::ExplorerOnly,
        true,
        false,
        false,
        false,
        true,
        false
    ));
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::ExplorerOnly,
        true,
        false,
        false,
        false,
        true,
        true
    ));

    // Detached: never reached.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::Global,
        true,
        true,
        true,
        true,
        false,
        true
    ));
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::ExplorerOnly,
        true,
        false,
        false,
        true,
        false,
        true
    ));
}

/// `shortcut_reaches_the_pin` under `InFocusOnly` (the default):
/// `explorer_focused && follow_selection && listing_item_focused`, then the same
/// always-on-top/detached bounds (`global_mode_reaches_the_pin`).
///
/// `listing_item_focused` excludes chrome focus and empty folders
/// (`src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::listing_item_focused`).
#[test]
fn in_focus_only_counts_a_followed_listing_item_as_in_focus() {
    use crate::config::config::PinShortcutsMode;

    // No listing in front: not reached.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        false,
        true,
        true,
        false,
        false,
        true
    ));
    // Listing in front but Follow Selection off: not reached.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        false,
        true,
        false,
        false,
        true
    ));
    // Listing in front, focus on chrome or empty folder: not reached.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        false,
        false,
        false,
        true
    ));
    // Listing in front with a focused file-view item followed: reached.
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        true,
        false,
        false,
        true
    ));

    // Always-on-top: only with Affect Always On Top.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        true,
        false,
        true,
        false
    ));
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        true,
        false,
        true,
        true
    ));

    // Detached: never reached.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        true,
        true,
        false,
        true
    ));
}

/// A pick through `update_pinned_preview` under `Out of Focus → Close` still sends
/// `PreviewMessage::PinUpdate`, never a close: only a mouse press outside this app's windows is
/// counted by the hook and closes the pin on the tick (`a_press_elsewhere_closes_the_pin`).
#[test]
fn a_pick_in_the_listing_stays_an_update_under_out_of_focus_close() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let before = CONFIG.lock().ok().map(|config| config.pin_out_of_focus);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_out_of_focus = PinOutOfFocus::Close;
    }

    let (sender, answers) = channel();
    let previous_sender = PREVIEW_SENDER
        .lock()
        .ok()
        .and_then(|mut held| held.replace(sender));
    stand_pin(Some(PinnedPreview {
        path: PathBuf::from("the-file-on-the-window.png"),
        ..PinnedPreview::for_test()
    }));
    update_pinned_preview(Path::new("another-file.png"));
    let sent = answers.try_recv();

    if let Ok(mut held) = PREVIEW_SENDER.lock() {
        *held = previous_sender;
    }
    stand_pin(previous_pin);
    if let (Ok(mut config), Some(before)) = (CONFIG.lock(), before) {
        config.pin_out_of_focus = before;
    }

    assert!(
        matches!(
            sent,
            Ok(PreviewMessage::PinUpdate(ref path)) if path == Path::new("another-file.png")
        ),
        "a pick in the listing is still the update `Update Preview` asks for under Close"
    );
}

/// An exited ffplay sound's handle must survive the volume path's liveness question: `ramp_pin_volume`
/// asks `pin_level_is_immediate` -> `ffplay_holds_the_level` every tick, and while that predicate
/// used the reaping `is_video_process_running`, it cleared `media.video_process` the moment the
/// child exited. `wrap_audio_player` then found no player and never applied `End of File`: a pinned
/// sound stayed at its end forever (`4:29 / 4:29`, full bar, silence) and only a manual Next (fresh
/// player) moved it on. The predicate reads liveness without reaping; the reaping query still clears.
#[test]
fn an_exited_sound_player_is_not_reaped_by_the_volume_predicate() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_image = ffplay_window::video_process_image();

    let mut child = std::process::Command::new("cmd")
        .args(["/C", "exit", "0"])
        .stdin(std::process::Stdio::null())
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .spawn()
        .expect("a child that ends at once");
    let pid = child.id();
    let _ = child.wait();
    note_player_process(pid, FFPLAY_IMAGE_NAME);

    let mut media = create_loading_media(16, 16);
    media.media_type = MediaType::Audio;
    media.video_process = Some(PlayerProcess::Started(child));
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(media);
    }

    let holds = ffplay_window::ffplay_holds_the_level();
    let still_held = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.video_process.is_some()));
    let running = ffplay_window::is_video_process_running();
    let cleared = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| media.as_ref().map(|media| media.video_process.is_some()));

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    note_player_process(previous_pid, previous_image);

    assert!(!holds, "an ended player holds no level");
    assert_eq!(
        still_held,
        Some(true),
        "but the liveness question left the exited player in the media slot: the pass-end read \
         (`wrap_audio_player`) is the one that consumes the exit"
    );
    assert!(!running, "the reaping query still reports the player gone");
    assert_eq!(
        cleared,
        Some(false),
        "and that query is the one that clears the exited player for later ticks"
    );
}

/// A pinned FFmpeg sound's `End of File = Jump` at its pass end keeps the app clock at the end of
/// the pass while the walk asks for the next file — the card holds `4:29 / 4:29` instead of
/// blanking to `elapsed = None` (the facts/clock row reflow flash a manual Next never shows) — and
/// the card chrome drops to the play glyph because the player is gone (`pinned_audio_chrome` reads
/// the live player), which also stops the 30 fps playing repaint while the next file loads.
#[test]
fn a_pinned_sounds_end_of_file_walk_keeps_the_clock_at_the_end() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let _end_of_file = EndOfFileSwitch::put(PinEndOfFile::Continue);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_image = ffplay_window::video_process_image();
    if let Ok(mut pending) = PIN_JOBS.0.lock() {
        *pending = None;
    }

    let folder = std::env::temp_dir().join("rust-hover-preview-pin-sound-eof");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("song.opus");
    std::fs::write(&path, b"OggS").expect("a file");
    audio_track::remember(
        &path,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("Opus".to_string()),
            rate: Some(48_000),
            channels: Some(2),
            bitrate: Some(139_000),
            duration: Some(269.02),
        },
    );

    let mut pin = sound_pin();
    pin.path = path.clone();
    stand_pin(Some(pin));

    let mut child = std::process::Command::new("cmd")
        .args(["/C", "exit", "0"])
        .stdin(std::process::Stdio::null())
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .spawn()
        .expect("a child that ends at once");
    let pid = child.id();
    let _ = child.wait();
    note_player_process(pid, FFPLAY_IMAGE_NAME);

    let mut media = create_loading_media(16, 16);
    media.media_type = MediaType::Audio;
    media.video_process = Some(PlayerProcess::Started(child));
    // Seeked to 4:27 three seconds ago: the app clock is past the 4:29 end.
    let mut started = Some(Instant::now() - Duration::from_secs(3));
    let mut offset = 267.0;
    let mut paused = None;
    let mut wait = None;
    wrap_audio_player(
        &mut media,
        &path,
        &mut started,
        &mut offset,
        &mut paused,
        &mut wait,
        None,
    );
    let (elapsed, duration) = audio_clock(&path, started, offset, paused);
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(media);
    }
    let playing = pinned_audio_chrome(paused).map(|chrome| chrome.playing);
    let job = PIN_JOBS
        .0
        .lock()
        .ok()
        .and_then(|mut pending| pending.take());

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);
    let _ = std::fs::remove_file(&path);

    assert!(
        wait.is_some(),
        "the walk's wait arc is armed for the folder read"
    );
    assert_eq!(
        elapsed,
        Some(269.02),
        "the card clock stays at the end of the pass while the walk is out, not `elapsed = None`"
    );
    assert_eq!(duration, Some(269.02), "against the file's own length");
    assert!(
        matches!(job, Some(PinJob::Walk { ref at, step: 1, .. }) if at == &path),
        "the pass end asked the walk for the next file"
    );
    assert_eq!(
        playing,
        Some(false),
        "the card shows the play glyph while no player is behind it, so it stops repainting at \
         the playing 30 fps cadence"
    );
}

/// `pinned_audio_chrome`'s play glyph for a sound card reads the live player: an FFmpeg sound
/// plays only while a player process is behind it (`CURRENT_MEDIA.video_process`), and is held only
/// when `paused` is written down. Between passes (the exited player peeled off at End of File, the
/// next file not landed yet) or after a kill, the card shows the play glyph instead of a pause glyph
/// over silence.
#[test]
fn a_sound_cards_play_glyph_reads_the_live_player() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pid = VIDEO_PID.load(Ordering::SeqCst);
    let previous_image = ffplay_window::video_process_image();

    let path = std::env::temp_dir()
        .join("rust-hover-preview-sound-chrome")
        .join("song.opus");
    audio_track::remember(
        &path,
        audio_track::Track {
            player: audio_track::Player::Ffmpeg,
            codec: Some("Opus".to_string()),
            rate: Some(48_000),
            channels: Some(2),
            bitrate: Some(139_000),
            duration: Some(180.0),
        },
    );
    let mut pin = sound_pin();
    pin.path = path.clone();
    stand_pin(Some(pin));
    note_player_process(101, FFPLAY_IMAGE_NAME);

    let mut media = create_loading_media(16, 16);
    media.media_type = MediaType::Audio;
    media.video_process = Some(PlayerProcess::Noted(101));
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(media);
    }
    let live = pinned_audio_chrome(None).map(|chrome| chrome.playing);
    let held = pinned_audio_chrome(Some(12.0)).map(|chrome| chrome.playing);

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(media) = slot.as_mut() {
            media.video_process = None;
        }
    }
    let gone = pinned_audio_chrome(None).map(|chrome| chrome.playing);

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
    note_player_process(previous_pid, previous_image);
    stand_pin(previous_pin);

    assert_eq!(
        live,
        Some(true),
        "a sound with a player behind it is playing"
    );
    assert_eq!(
        held,
        Some(false),
        "a held sound (no player, `paused`) is not"
    );
    assert_eq!(
        gone,
        Some(false),
        "a sound with no player behind it and no hold is not playing: between passes or killed"
    );
}
