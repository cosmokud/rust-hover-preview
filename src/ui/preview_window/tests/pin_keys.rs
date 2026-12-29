use super::*;
use windows::Win32::UI::WindowsAndMessaging::{
    HC_ACTION, KBDLLHOOKSTRUCT, KBDLLHOOKSTRUCT_FLAGS, WM_KEYDOWN,
};

/// A pin up, with nothing being dragged and nothing on the keyboard.
fn a_pin_awaiting_a_press() {
    stand_pin(Some(PinnedPreview::for_test()));
}

/// A press that lands on a pin takes the pointer for the drag it begins, and a drag it
/// could not begin lets the pointer go instead.
///
/// The two halves are one decision and only one of them used to be reachable. Taking the
/// pointer is what a press on a pinned window is for — a drag answers nothing until the hand
/// lets go, so without the capture the window stops following the hand — but the capture was
/// taken unconditionally, and a pin taken down between the press being read and the drag being
/// installed left the window holding the pointer for the whole desktop with nothing that
/// would ever release it. Every mouse message then went to that window rather than to
/// whatever the pointer was aimed at, and clicking elsewhere appeared to bring it back.
///
/// The order is load-bearing as well as the two halves: the pointer is asked for *before* the
/// window's own box, so a machine that will not say where the pointer is never gets asked
/// where its window stands — there is nothing to measure a drag against, and a drag begun
/// from a box alone is a drag from the wrong origin.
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

    // No pin to put the drag in, and the pointer is let go rather than left taken. This is
    // the branch that used to be unreachable: the capture was taken on the way in and only
    // released by a release that a window with no drag never sees.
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

/// A press on a window that cannot say where it is takes nothing at all.
///
/// Both of the refusals are real answers a real machine gives — `GetCursorPos` and
/// `GetWindowRect` can both be refused — and the second one is the dangerous case: the drag
/// was already installed by the time the window's own box is asked for, so a refusal here
/// leaves a drag in the pin with no origin to measure against and no capture to have been
/// taken, which is a drag the loop carries on from a window that is not where it was.
///
/// So the order is what answers it: the window's box is asked for *before* the drag is
/// installed, and a refusal returns with nothing installed and nothing taken.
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

/// The two ends of a capture are one list, and they are asked of the same window.
///
/// A drag begun by a message is ended by the message that releases it and a drag begun out of
/// the hook's published button state is ended by the tick instead, but both are the same
/// work: the pointer this window took for the drag is let go of. They were two hand-written
/// halves — a `SetCapture` on the way in and a `release_pin_capture` on the way out — and
/// nothing said they had to agree about which window.
///
/// The player's window is **not** on this list, and the reason is what a drag is: a gesture moves
/// this app's window and one rectangle, and the film is a thumbnail of a source window nothing of
/// the gesture touches (see `pin_film_thumbnail`). What this asserts is the negative of it: the
/// release puts the pointer back and repaints, and touches nothing of somebody else's.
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

    // And a second end has nothing to *repaint*: the drag is taken out of the pin by the first,
    // so the second road finds nothing rather than drawing for a drag that has already been let go
    // of. It does still hand the pointer back, because that is the one thing a road cannot know it
    // has no business doing — a capture taken from under a drag is Windows' to report and nobody
    // else's to reason about, so every end lets go of it (see `release_the_pointer`). On the
    // machine that release finds no capture to give back, which is the answer the recorder records
    // rather than the absence of one.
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
    // A window with no transport bar is its media with a caption on top; one that plays
    // carries the bar as well, which is a band the media gives up at the bottom.
    let window = (100, 100, 500, 600);
    assert_eq!(
        content_box_of(window, 96, false, false, pinned_caption_height(96, None), 0),
        (100, 130, 500, 600)
    );
    assert_eq!(
        content_box_of(window, 96, true, false, pinned_caption_height(96, None), 0),
        (100, 130, 500, 570)
    );

    // And a kind whose chrome is drawn over its media has no bands at all: its window is its
    // media, and the caption and the bar are strips *of* it rather than room beside it.
    assert_eq!(
        content_box_of(window, 96, false, true, pinned_caption_height(96, None), 0),
        window
    );
    assert_eq!(
        content_box_of(window, 96, true, true, pinned_caption_height(96, None), 0),
        window
    );
}

/// A key pressed on a pin that is the window the user is in walks the pin's own folder, and a
/// Space thrown at the same window holds a sound or lets it go.
///
/// The gate is the window itself, not a reading of the keyboard: these keys arrive here
/// because Windows routed them to the pin, and that is a thing Windows does and not a
/// thing this app polls for. So the mapping is the whole of what decides which keys a pin
/// answers, and a key it does not answer is a key the listing behind it is sent as usual.
///
/// The two arrows a page of text has a caret for are the page's own commands rather than the
/// folder's, and which of the two a window means is asked where the file in it is known (see
/// `pin_command_request`).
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

    // Nor is any other key the pin's to answer. An unmodified letter belongs to whatever
    // the user is typing into, and a modified one is a command of some other program: both
    // are keys this window was never asked about, and answering them would be a preview
    // acting on the keyboard it is merely standing in front of.
    for vk in [VK_A.0 as i32, VK_C.0 as i32, 0x41, 0x09, 0x2E, 0x2D, 0x5B] {
        assert_eq!(
            pinned_key_command(vk),
            None,
            "{vk:#x} is nobody's to answer with"
        );
    }
}

/// The hook's command numbers stay in step with the pin's own: `Space` is the play/pause command
/// where it is not the pin key, and the pin key's own command where it is (see
/// `PIN_COMMAND_PIN_KEY`), so a press is never acted on twice or swallowed for nothing.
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

/// A key held down is one press and not a run of them. Windows repeats the key it is holding,
/// and a play/pause answered on every repeat is a sound flickering between playing and held
/// for as long as the hand is on the key; a walk is a thing a hand can sensibly hold down, so
/// the arrows still repeat.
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

/// A Space in a pin is the pause of the player the file on screen is played by, and that is
/// the file's answer rather than the key's: a video is played by the pin's own transport and
/// a sound by the clock behind its card, so the one key is two different actions.
///
/// What a failure here means is one of the two swallowed. A video read as a sound's is a
/// video that cannot be held with the keyboard at all — a picture that runs to its end while
/// the bar underneath it holds what a press on it holds — and a sound read as a video's is a
/// card with no clock moved under it, drawn at a second nothing is playing to.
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

/// A Space in a pin of anything that is not being played does nothing at all, and doing
/// nothing is the whole of the answer.
///
/// A picture and a page have no player behind them that a key could hold, and a pin whose
/// media is not there has nothing a key is about. Guessing for them would be worse than
/// refusing: a key answered with the wrong player's pause is a pin acting on a file that has
/// no playback — the exact swallowing this is, arrived at from the other side.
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

/// A seek taken of a sound that is playing leaves it playing, and that is the whole of what a
/// second seek depends on: a sound left recorded as held reads as a pause to the next press,
/// so the card stands at one second over a sound that is still going — and no further seek
/// does anything at all, because a hold is what a seek moves rather than one it follows,
/// until a key is pressed and lifted again.
#[test]
fn a_seek_of_a_playing_sound_leaves_it_playing() {
    let (started, from, held) = pinned_audio_after_seek(true, true, 90.0);
    assert!(started.is_some(), "a player came up for the second named");
    assert_eq!(from, 90.0, "and the card's clock is counted from it");
    assert_eq!(
        held, None,
        "while a sound that is playing is not left recorded as held"
    );

    // So the next press is a second seek rather than a hold being moved, and the sound goes on
    // being played while the card follows it to the new second.
    let (started, from, held) = pinned_audio_after_seek(held.is_none(), true, 30.0);
    assert!(
        started.is_some(),
        "and it is a real seek, with a player of its own"
    );
    assert_eq!(from, 30.0, "begun at the second the hand named");
    assert_eq!(held, None, "and still nothing held over it");

    // A player that did not come up is a card with no clock rather than a hold over a sound
    // that is not playing: a decoder that would not have the file gives that answer at any level.
    assert_eq!(
        pinned_audio_after_seek(true, false, 90.0),
        (None, 90.0, None),
        "a sound with no player behind it has neither a clock nor a pause"
    );

    // And a sound a key is holding is held at the second rather than begun again by it, so
    // the key is what sets it going, from where the hand put it.
    assert_eq!(
        pinned_audio_after_seek(false, false, 90.0),
        (None, 90.0, Some(90.0)),
        "a seek of a held sound moves the hold rather than starting it"
    );
}

/// Two files of the *same* loudness were played two decibels apart, because the meter was
/// reading a peak and not the loudness: one file's loudest sample happened to sit at `0 dBFS`
/// and the other's at `-2 dBFS`, and a gain that brings a peak to full scale is therefore a
/// gain that says how hard the file was limited rather than how loud it is. The two reports
/// below are the whole of that, verbatim: `Bayangan Di Cermin3.mp3` and `Bayangan Di Cermin3
/// (1).mp3`, which measure `-13.3 LUFS` each and whose loudest samples are 2 dB apart.
///
/// What is read is the meter that measures loudness — FFmpeg's `ebur128`, whose `Summary` is
/// ITU-R BS.1770 integrated loudness — and what comes of it is the same gain for both.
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

    // `-13.3 LUFS` against a target of `-14` is `-0.7 dB` for both files and the same
    // `-0.7 dB` for the pair, which is the whole of what went wrong: two files within a tenth
    // of a dB of each other are now within a tenth of a dB of each other.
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

    // The whole of what the toggle is for: the file that is quiet by a *measurement* rather
    // than by a limitation is brought up to the target, and where that much gain would carry
    // the file's own peaks past the ceiling it is held there instead — `-6 dBFS` of true peak
    // has 5 dB of room under `-1 dBFS`, and 5 dB is what it is given of the 16 it asks for.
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

    // And a file of silence has nothing to measure and nothing to clip: its true peak is
    // `-inf`, which is the same answer a meter that failed gives, and it is played as it holds.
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

/// A file the probe says the engine can decode is not necessarily played by it: `Normalize`
/// puts a gain on a file, and a gain is an FFmpeg filter the engine cannot be handed — so such
/// a file is played by FFmpeg while every question asked while it plays used to branch on the
/// probe and speak to an engine with no session. That is a bar press that seeks nothing, on
/// exactly the quiet files a machine full of them has.
#[test]
fn a_gain_puts_a_probed_native_sound_on_ffmpegs_player() {
    // A gain of one is a gain like any other: it is the answer for a file that measures at the
    // target already, and it is played through the same filter as every other gain rather than
    // being read as a stand-in for "nothing was measured".
    assert_eq!(
        player_for_gain(Player::Native, true, Some(1.0)),
        Player::Ffmpeg,
        "a measured gain of one is still FFmpeg's filter, so FFmpeg is what plays the file"
    );

    // And one nothing has measured, which is the hover before the scan answers.
    assert_eq!(
        player_for_gain(Player::Native, true, None),
        Player::Native,
        "a file nothing has measured is played by the engine that was probed for it"
    );

    // And the case that broke: the engine has a decoder for the file, and a gain sends the
    // sound to FFmpeg regardless.
    assert_eq!(
        player_for_gain(Player::Native, true, Some(1.38)),
        Player::Ffmpeg,
        "a measured gain is FFmpeg's filter, so FFmpeg is what plays the file"
    );

    // With `Normalize` off there is no gain to apply whatever was measured, so the probe is
    // the whole of the answer again.
    assert_eq!(
        player_for_gain(Player::Native, false, Some(1.38)),
        Player::Native,
        "a gain measured while Normalize was off is not applied, so nothing moves the file"
    );

    // And a file the engine cannot play is FFmpeg's whatever its gain is — the answer is only
    // ever moved towards FFmpeg, never away from it.
    assert_eq!(
        player_for_gain(Player::Ffmpeg, true, Some(1.0)),
        Player::Ffmpeg,
        "a file the engine cannot decode stays with FFmpeg"
    );
}

/// A card is drawn at the second a key held a sound at rather than with no clock at all: a    /// player of this app's is ended to pause one, so the clock that measured it is gone, and a
/// card that has forgotten where the file was left says nothing about the pause — which is
/// the one thing a pause has to say.
#[test]
fn a_sound_a_key_held_is_drawn_where_it_was_held() {
    let _room = the_room_to_itself();
    // A sound the pointer is on is a hover's, so no pin is up while its clock is measured: the
    // rule it goes round by is the hover's own switch rather than a pin's (see `pin_audio_loops`).
    // Stood rather than assumed, so that a pin another test left standing cannot decide it.
    stand_pin(None);
    let (_folder, path) = a_sound_of_three_minutes();

    // A sound this app plays is measured by its own clock over the moment its player was
    // started, counted from the second it was started at — so a file dropped into the middle
    // of itself draws its bar where it is rather than at the beginning.
    let started = Instant::now() - Duration::from_secs(10);
    let (playing, length) = audio_clock(&path, Some(started), 30.0, None);
    assert!(
        playing.is_some_and(|at| (at - 40.0).abs() < 0.5),
        "thirty seconds into a file plus ten of playing is forty: {playing:?}"
    );
    assert_eq!(length, Some(180.0), "and the whole is the file's own");

    // A sound held is drawn where it was held, and at nothing else: the clock that measured
    // it is gone, so this is the only thing that can say where in the file it was left.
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

    // While a card with no player behind it says nothing about where the sound is at all,
    // which is the answer a file nothing will play gives.
    assert_eq!(
        audio_clock(&path, None, 0.0, None).0,
        None,
        "a card with nothing playing it has no clock to draw"
    );

    // And a sound still inside its file is never drawn past the end of it, whatever the
    // header said the length was. A container's length is a header's reading of itself and
    // is a little out for some formats, so wrapping this clock on it would put the card back
    // at 0:00 — with a sub-second position, which is a pixel or two of bar and a clock still
    // reading zero — a moment before the sound was really over, and the bar would then step
    // backwards as the pass turned over for real (see `wrap_audio_player`).
    //
    // A rule about a pass this side turns over, so the loop is off here: a player that takes
    // the file round on its own has no exit for this side to turn a pass over at, and its
    // clock is the thing that goes round instead (see `player_loops_itself`).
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

/// A sound the engine Windows has is drawn against the length its own *file* answers for: the
/// probe's number where the file has one — which for a raw AAC stream is the length its frames
/// were counted to, and not the estimate the engine reads off the bit rate (see `aac_stream`)
/// — and the engine's own where the file says nothing, which is a container that states no
/// length of its own.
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

/// The sound's own loop switch, put where the two clock tests below ask and put back when the
/// guard is dropped, so a test beside this one is answered with the machine's own — the way the
/// two `Audio Seek` settings are put (see `pin_audio_seek::SeekSettings`).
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

/// A sound the two clock tests below are measured for, written where a test asks and remembered
/// the way every sound ever probed is: a three-minute file, so a pass of it is a number the
/// assertions about it can be read against.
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

/// A player that takes the file round itself never exits, so the clock is the only thing that
/// can say where the sound is — and a clock held at the whole of the file is a seekbar that
/// has stopped moving under a sound still being heard.
///
/// This is the pin's `End of File → Loop` left alone on a file the player loops on its own:
/// the pass after the first is the player's own, no process exits, nothing turns a pass over,
/// and a card whose clock clamps at the length it is measured against stands at the end of the
/// file for as long as the sound plays. Three passes on it says which second of the third pass
/// the sound is at, which is the one thing that keeps the bar moving.
#[test]
fn the_clock_of_a_player_that_loops_itself_goes_round_with_it() {
    let _room = the_room_to_itself();
    // A hover's clock again, so no pin is up to answer for it (see `pin_audio_loops`).
    stand_pin(None);
    let _loop_on = LoopSwitch::put(true);
    let (_folder, path) = a_sound_of_three_minutes();

    // Two whole passes and forty-two seconds on, counted from the beginning of the file the
    // way a player begun there is: forty-two seconds into the third pass.
    let three = Instant::now() - Duration::from_secs_f64(180.0 * 2.0 + 42.0);
    let (playing, length) = audio_clock(&path, Some(three), 0.0, None);
    assert_eq!(length, Some(180.0), "and the whole is still the file's own");
    assert!(
        playing.is_some_and(|at| (at - 42.0).abs() < 0.5),
        "two passes and forty-two seconds on is forty-two seconds in: {playing:?}"
    );

    // And never the whole of the file, whatever the pass: that is the seekbar standing still
    // at the end of a sound that is on its fourth time round.
    let many = Instant::now() - Duration::from_secs_f64(180.0 * 6.0 + 179.7);
    assert!(
        audio_clock(&path, Some(many), 0.0, None)
            .0
            .is_some_and(|at| at < 180.0),
        "a clock for a player that goes round itself is never left at the end of the file"
    );

    let _ = std::fs::remove_dir_all(&_folder);
}

/// The note that the keyboard was taken is dropped on every road out of a pin, and kept
/// everywhere else.
///
/// The note is what makes a handover happen at all. A window hidden while it still holds the
/// focus leaves Windows to pick what to activate next, and a `WS_EX_TOOLWINDOW` popup is not
/// reliably followed by the Explorer window that was in front a moment ago — so the claim is
/// what a teardown asks before it goes to the trouble of putting the keyboard back, and
/// leaving it standing on a road out is what strands a caret on a window that is not there.
///
/// Which window the user is in is not asked here, because it is not this claim's job: that is
/// `GetFocus` (see `pin_is_focused`), which is the one answer that cannot be wrong.
#[test]
fn the_keyboard_is_dropped_on_every_road_out_of_a_pin() {
    let _room = the_room_to_itself();

    install(PinnedPreview::for_test());
    assert!(
        !pin_holds_a_keyboard(),
        "a pin that has just come up has taken no keyboard, so owes nobody a handover"
    );

    // Windows taking the focus away is the user clicking into something else: the window now
    // in front holds the keyboard, so there is nothing to hand over and the claim is dropped.
    take_keyboard(0x2000, true);
    pin_release_focus();
    assert!(
        !pin_holds_a_keyboard(),
        "losing the focus drops the claim with it"
    );

    // A pin ending is the road that has to do the work: it drops the claim and hands the
    // keyboard back, and the handover is what that claim is asked for.
    take_keyboard(0x2000, true);
    end_pin(Reason::Closed, &Win32PinWindow);
    assert!(
        !pin_holds_a_keyboard(),
        "a pin that is over holds no keyboard, and remembers no window to hand it back to"
    );
}

/// **The pin key's own answers: a bubble comes back, and a standing pin is closed.**
///
/// The second press of the pin mode shortcut takes pin mode down again — the same close `Esc`
/// and the close button ask for — in the focused case it always had, and from wherever the user
/// is working under `Global Mode`. A bubble is the collapsed half: the key that put it away brings
/// it back where the keyboard is in Explorer under `Explorer Only`, anywhere under `Global
/// Mode`, and under `In-Focus Only` only where the bubble itself holds the keyboard.
#[test]
fn the_pin_key_closes_a_standing_pin_and_brings_a_bubble_back() {
    use crate::config::config::PinShortcutsMode;

    // The bubble: answered where the listing is in front, and anywhere under `Global Mode`.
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

    // The standing pin: a pin the user is in closes on the key with `Global Mode` off, and one
    // that is not in front is left alone until `Global Mode` says the shortcut is global.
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

    // A document's window is Chromium's: the hook only gives the key to the pin there under
    // `Prioritize Shortcuts`, and the loop only closes the pin on a press the hook counted.
    assert!(
        !pin_key_closes_the_pin(false, false, true, false, false),
        "a document's page keeps its own Space while Prioritize Shortcuts is off"
    );
    assert!(
        pin_key_closes_the_pin(false, false, true, true, false),
        "and the pin closes on it where Prioritize Shortcuts took the key from the page"
    );

    // A pinned model's band is f3d's pointer: a middle press there is the engine's pan.
    assert!(
        !pin_key_closes_the_pin(true, true, false, true, true),
        "a middle press on a model's band is the engine's pan, not the pin key"
    );
}

/// **A Space is a shortcut of the file on screen only where it plays something.** A video's
/// transport and a sound's clock are played by it, so the pin key leaves the key to them unless
/// `Prioritize Shortcuts` turns the conflict over; a picture, a page and an archive have no such
/// shortcut, so the pin key is the only answer there is.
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

/// A bubble's Space is its media's play/pause unless `Prioritize Shortcuts` turns the conflict
/// over, in which case the pin key's own answer — bringing the collapsed pin back — is what the
/// key asks for. A picture's or a page's bubble has no Space shortcut to leave in charge either
/// way.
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

/// **The file the pin key asked for is the pin arriving, and a pin that is not up yet is exactly
/// what the take-up needs.**
///
/// The pin key's request is a file installed with no pin standing — that is what arriving is — and
/// the loop reads that request with a guard meant for the other install: a file stepping onto a pin
/// that is up. The guard asked `pinned()`, so every take-up out of a hover was dropped as "a pin
/// that has ended is not given a file", and the key did nothing at all: no window, no caption, no
/// pin, forever, however long the hand waited. Hovering was untouched, which is what made it look
/// like a dead key rather than a dead pin.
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

    // No pin standing: the state the key's own request is read in, and the one it used to be
    // refused in.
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

    // A pin that is up takes a file stepping onto it, which is the half of the guard that was
    // always right.
    stand_pin(Some(PinnedPreview::for_test()));
    assert!(pinned(), "a pin stands");
    assert!(
        arrival_is_taken_up(&stepping),
        "a file stepping onto a pin that is up is the window showing another file"
    );

    stand_pin(None);
}

/// The pin's own `End of File`, put where the tests below ask it and put back when the guard is
/// dropped, the way the sound's loop switch is (`LoopSwitch`) and the two `Audio Seek` settings
/// are (see `pin_audio_seek::SeekSettings`).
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

/// A sound a pin is about to show is begun with the pin's own `End of File`, and never with the
/// hover's `Loop` — which is the whole of a bug the file's own path used to answer wrongly.
///
/// A swap begins the incoming sound's player *before* the install writes the new path into the pin
/// (see `swap_pinned_media`), so for the length of that moment the pin is still showing the file
/// before the one this player is for. Asking the path who owned the sound answered "no pin", and a
/// hovered sound loops by default: the sound the walk stepped to was begun at the beginning of its
/// file as a player that takes the file round on its own (`player_loops_itself`), and one of those
/// never exits — so no pass of it ever ended, the pin's `End of File → Jump` was never read again,
/// and the card's clock, which does ask the pin's answer, stood at the whole of the file from the
/// first pass on (see `audio_clock`). It is the sound heard going round for ever under a bar
/// frozen at `4:48/4:48`, and it is why the row that had been respected all along stopped being
/// respected the moment the walk stepped to the next file.
#[test]
fn a_sound_a_pin_is_about_to_show_is_begun_with_the_pin_s_end_of_file() {
    let _room = the_room_to_itself();
    let _hover_loops = LoopSwitch::put(true);
    let _end_of_file = EndOfFileSwitch::put(PinEndOfFile::Continue);

    // Nothing pinned: the sound on screen is a hover's, and the hover's own switch is the rule it
    // goes round by.
    stand_pin(None);
    assert!(
        pin_audio_loops(),
        "a hovered sound goes round where the hover's own Loop says so"
    );
    assert!(
        player_loops_itself(pin_audio_loops(), 0.0),
        "and a hovered sound begun at the beginning of its file is one the player loops itself"
    );

    // A pin is up showing another file, which is the moment a swap begins the incoming sound's
    // player.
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

/// A sound a pin takes up is begun again where the two rules for the end of its file disagree, and
/// left exactly where it is where they agree.
///
/// A pin comes up on the sound the hover was already playing and no player is begun for it at the
/// take-up, so the rule it goes round by is the hover's while the `End of File` the card is
/// thereafter drawn against is the pin's own: a sound the pin says `Jump` and its player takes
/// round itself is one no setting of the pin's can ever reach, with a card held at the whole of
/// the file (see `take_up_pinned_audio`).
#[test]
fn a_sound_a_pin_takes_up_is_begun_again_only_where_the_two_rules_disagree() {
    assert!(
        a_taken_up_sound_is_begun_again(true, false, 0.0),
        "a sound the hover began looping itself, under a pin whose own end of file is Jump, is one the pin has to begin again"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(true, true, 0.0),
        "where both rules say a sound goes round, there is nothing for the pin to begin again"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(false, true, 0.0),
        "and a sound the hover plays once is not begun again for a pin that loops it either"
    );
    assert!(
        !a_taken_up_sound_is_begun_again(true, false, 30.0),
        "a sound the hover began half way into its file has no loop of its own, so nothing disagrees about it"
    );
}

/// The pin's own end of a taken-up sound is applied at the seam of its pass where the file has a
/// long way to go, and only there: a beginning-again is what is heard as a gap, so it is kept for
/// the cases where there is no seam this side can name or aim at (see `a_pass_end_is_owed`).
#[test]
fn a_pass_end_is_owed_only_where_there_is_a_seam_to_apply_it_at() {
    assert!(
        a_pass_end_is_owed(true, false, 0.0, 4.0, Some(180.0)),
        "a looping hover taken up by a pin that continues at the end of the file has a long pass left: it is played out and owed its end"
    );
    assert!(
        !a_pass_end_is_owed(true, false, 0.0, 179.8, Some(180.0)),
        "a file whose end is already at hand is the next tick's seam, so it is begun again as it always was"
    );
    assert!(
        !a_pass_end_is_owed(true, false, 0.0, 4.0, None),
        "a length nothing here can name leaves no seam to aim at, so the sound is begun again"
    );
    assert!(
        !a_pass_end_is_owed(true, true, 0.0, 4.0, Some(180.0)),
        "where both rules say the sound goes round there is nothing owed"
    );
}

/// The clock says its pass has come round in the two shapes the two players' clocks take at the
/// seam: held at the length of the file, or fallen back past the second the sound was taken up at
/// (see `a_sound_has_gone_round`).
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

/// A pin taken up on a looping sound with most of its file left owes itself the end of that pass
/// rather than beginning the player again: the debt is what the tick applies the pin's own `End of
/// File` at the seam from, and nothing has restarted the player to make it (see
/// `owe_a_pass_end` and `end_a_sound_a_pin_took_up`).
#[test]
fn a_sound_a_pin_takes_up_mid_pass_is_left_playing_and_owed_its_end() {
    let _room = the_room_to_itself();
    let path = PathBuf::from("the-sound-a-pin-takes-up.flac");
    stand_pin(Some(PinnedPreview {
        path: path.clone(),
        ..PinnedPreview::for_test()
    }));
    drop_the_owed_pass_end();

    // The take-up's own decision, on the facts of a hover four seconds into a long sound under a
    // pin whose `End of File` is `Continue`.
    let played = 4.0;
    assert!(a_pass_end_is_owed(true, false, 0.0, played, Some(180.0)));
    owe_a_pass_end(&path, played);

    assert_eq!(
        owed_pass_end(),
        Some(OwedEnd {
            path: path.clone(),
            from: played,
        }),
        "the sound is owed the end of its pass, which is where the pin's rule is applied rather than by a player begun under it"
    );

    // A fresh start is a sound begun again — a seek, a resume, a swap — and it supersedes the debt.
    drop_the_owed_pass_end();
    assert!(
        owed_pass_end().is_none(),
        "a sound begun again owes nothing: the rule it was begun with is the one it ends by"
    );

    stand_pin(None);
}

/// The pin key is answered by what is *on screen*, and for the three kinds the engine
/// draws that is the engine's own window rather than any media of this app's — the slot
/// behind one is empty by design, or holds the spinner that stood in for the page until it
/// landed. Reading the slot alone is what made the key do nothing at all over an `.html`
/// with **Render HTML** on, an SVG document and a font specimen, while the very same key
/// worked over everything else.
///
/// **A video whose first frame is still coming is not on screen yet.** The media slot holds
/// the placeholder the load landed with and the window holds the spinner at the wait's own
/// box, so pinning there would put the pin at the spinner's corner over the pointer instead
/// of at the box the video was laid out in (see `FirstFrameWait`).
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

/// What is not settled stays unpinnable: a spinner over a file of this app's own is still a
/// promise, and the engine saying it is showing a file is the only thing that settles the
/// three kinds it draws.
#[test]
fn what_is_on_screen_is_settled_by_the_engine_as_well_as_by_the_media() {
    // Everything this app draws is settled by its own media, and a spinner never is.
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

    // A document, a specimen and a page of HTML: the engine has put the file up, so there
    // is a preview on screen — with no media of ours behind it at all, which is the whole
    // of what used to stop the key.
    assert!(
        pin_screen_is_settled(None, true),
        "a page the engine is showing is a preview, whatever the media slot says"
    );
    assert!(
        pin_screen_is_settled(Some(MediaType::Loading), true),
        "the spinner left behind by a page that has landed does not un-settle it"
    );
}

/// The tray's `Text → Render HTML` switch, stood where a test asks and put back when the guard is
/// dropped (the house pattern: `PagePutBack`). Shared with the tests that lay a page out, which
/// ask the same switch the other way round (`layout`).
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

/// A page of HTML the switch does not hand to the engine is a page this app draws, so a pin taken
/// up over one keeps the text frame the hover laid out rather than being given the engine's own
/// kind: nothing would be behind that, because the browser is never asked for the file.
///
/// It is the switch that makes a page the engine's — a name alone is not, which is the rule the
/// hover's own handover already followed (`HoverFacts::html_drawn_by_the_engine`) — so the pin's
/// read of the file has to ask it as well.
#[test]
fn a_page_of_html_the_switch_leaves_as_markup_stays_a_page_of_text_in_a_pin() {
    // The room as well as the switch: `Render HTML` is one setting for the whole process, and the
    // tests that stand it are the ones that must not see each other's (see `RenderHtml`).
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

/// A drawing under a name no vector list claims is a drawing this app replays: the layout measures
/// it with `vector_box` and the loader draws it with the replaying half of the kind. A pin taken up
/// over it therefore keeps that picture rather than being given the engine's own kind, which nothing
/// is behind — the browser is never asked for the file.
///
/// Which half of the vector kind a file falls in is a question of the name, and the name is what was
/// not asked here: a drawing is not a document because its bytes name one (`HoverFacts::svg_document`).
#[test]
fn a_drawing_under_a_name_no_vector_list_claims_is_replayed_in_a_pin() {
    let folder = std::env::temp_dir().join("rust-hover-preview-pin-keys");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a drawing under a name of its own.dat");

    // The front of an enhanced metafile: the record type every one opens with, the size it declares
    // for itself, and the two marks that tell it from the older metafile (see `content_type`).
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

/// A page of text put where the page's own keys are answered against it, with the flag the preview
/// loop publishes about it stood up as well: which key takes the page is a question about the media
/// the pin holds *and* about what the loop last said was on screen, so a test of it needs both (see
/// `TEXT_PREVIEW_HOLDING`). Both are put back when the guard is dropped.
struct PagePutBack {
    media: Option<MediaData>,
    holding: bool,
}

impl PagePutBack {
    /// A real page written into the temp folder and loaded the way a pin loads one, because where a
    /// page can be scrolled to is its own document's answer (see `scrollable_lines`).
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

/// A page of text answers the keys its own window maps to it, and the same keys are the folder's
/// walk to a pin that holds no page: what an up arrow means is the file in the window's answer
/// rather than the key's, the way a Space is (see `pinned_key_command`, `text_caret::command_move`
/// and `pin_command_request`).
#[test]
fn a_pin_holding_a_page_answers_the_keys_the_page_owns() {
    let _room = the_room_to_itself();
    a_pin_awaiting_a_press();

    // The keys, as the pin's own window maps them: the two arrows that are the page's caret, the two
    // page keys, and the two ends.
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
    // And a page key is not the toggle: a hand resting on one keeps turning pages rather than being
    // swallowed as a Space's repeat is (see `pinned_key_down_command`).
    assert_eq!(
        pinned_key_down_command(VK_NEXT.0 as i32, KEY_REPEAT),
        Some(PinCommand::PageOn),
        "a held page key keeps turning the page"
    );

    // A page whose lines wrap and whose box is small: a screenful is the box's own, and the ends are
    // the document's.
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

    // A page's keys are its caret's now: a page key asks the caret for a screenful rather than the
    // frame for a scroll, and `Home`/`End` for the line's two ends — the document's under `Ctrl`.
    // Every one of them is the page taking the key, which is what stops `pin_command_request`
    // walking the folder instead (see `text_caret::command_move`).
    //
    // The press comes first because a page is drawn unfocused: until it is pressed into, its keys are
    // the folder's (see `text_caret::page_has_focus`).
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

    // A pin that holds no page is a pin whose arrows are the folder's: the answer is what
    // `pin_command_request` reads to walk instead (see `pin_command_request`).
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

/// A page's caret is moved by the tick that may read the document and not by the key that asked: a key
/// writes the motion down and reads nothing, and the page is scrolled only as far as the caret needs
/// to be on it (see `text_caret::command_move`, `text_caret::settle` and
/// `TextPreviewState::scroll_to_show`).
///
/// The two halves are asked apart because they are two halves: a key that reached the document would
/// be a key that took the page's lock inside a window procedure, and a page that scrolled to the
/// caret every time would be a page that moved for a keystroke that stayed where it was.
#[test]
fn a_page_key_writes_its_move_down_and_the_page_is_scrolled_only_to_show_the_caret() {
    let _room = the_room_to_itself();
    // A page carries the state that is selected in it only in full mode, which is what a *pin* makes
    // of it rather than anything the configuration says (`current_text_options`): a page loaded with
    // no pin up has no caret to move and no selection to make, so this test used to pass only by
    // standing on the pin another test had left up.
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
    // The press a user makes before the keys are the page's, and it queues no move of its own: what it
    // does is put the caret down and focus the page (see `text_caret::page_has_focus`).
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

    // The scroll is the caret's to ask for, and it asks for one only where the caret would be off the
    // page: a move that lands inside the screenful moves nothing.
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

/// A key the hook answers for a pinned page is counted for the loop *and* wakes it.
///
/// The count is an atomic written on the hook's own thread, so a loop waiting for a pinned static
/// page reads it at the end of its own wait: `STATIC_PIN_WAIT_MS` rounded up to the system timer's
/// own 15.6 ms tick, which measured 62 ms — four frames of a 144 Hz display, and the whole of what
/// makes a caret lag the hand that pressed the key. The key is swallowed, so no message of it ever
/// reaches the loop: the signal is the only thing that tells it the key happened at all.
#[test]
fn a_caret_key_the_hook_answers_is_counted_and_wakes_the_loop() {
    let _room = the_room_to_itself();

    // The pin the hook answers for is whatever window is in front, because that is what the hook
    // asks Windows rather than remembers. A desktop with nothing in front has no window for a pin to
    // be, and there is nothing here to ask (see `pin_owns_caret`).
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.0.is_null() {
        return;
    }
    crate::app::seam::publish_pin_key_owner(foreground.0 as u64, 0);
    crate::app::seam::publish_find_bar_up(false);

    // The count and the signal are the process's own, so both are cleared here: what is read below
    // has to be this key's and not one left behind by a test beside this one.
    let _ = crate::app::seam::take_pin_key_presses();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }
    let counted = crate::app::seam::pin_key_counted();

    // A key-down the way the system hands it over: a low-level hook's `lParam` is the structure, and
    // `VK_DOWN` is the caret a line on.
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

/// **A press with nothing on screen to take up names the file under the hand**, and the file that comes of
/// it is taken rather than read: a name left standing is the next press pinning the file the last one was
/// over, and a press nothing answered for is a pin the user asked for that never came (see
/// `take_the_cold_pins_file` and `crate::app::seam::take_the_pointer_file`).
#[test]
fn a_press_with_nothing_on_screen_takes_the_file_under_the_hand_once() {
    let _room = the_room_to_itself();

    // Nothing published: the press names nothing, whatever the row is.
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

/// A cold pin's file is read for what it owes *before* the window is built, and what a press on it comes to
/// is exactly one of three answers — the load, the wait for a box, or nothing at all (see
/// `a_cold_pins_file_is_owed`). The three are the decisions a pin is taken up on, so they are what this asks:
/// an engine still owing the file its page is the wait, a folder and a file no kind previews are nothing, and
/// a file whose box is in hand is the load.
///
/// The engine's own half is asked of the machine it runs on — a document's page exists only once a reader has
/// been asked for it — so that half of the bottom of this is answered twice: as a wait where this machine has
/// a tier to ask, and as nothing at all where it has not (see `page_is_on_the_way`).
#[test]
fn a_cold_pin_is_the_load_the_wait_or_nothing_by_what_the_file_owes() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-cold-pin");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // A folder: no kind claims a directory, so there is no box to stand a window in.
    let mut waiting = None;
    assert_eq!(
        a_cold_pins_file_is_owed(&folder, 1, (1920, 1080), None, &mut waiting),
        ColdPinOwed::Nothing,
        "a folder is a press on something nothing can show: no window and no cross"
    );
    assert_eq!(waiting, None, "and nothing is waited on for it");

    // A name no list claims and whose bytes are nothing in particular: the same answer (see
    // `media_dimensions_of_kind` answering nothing for it).
    let unknown = folder.join("a-file-no-kind-previews.zzz");
    std::fs::write(&unknown, b"nothing any reader of this app's knows").expect("a written file");
    assert_eq!(
        a_cold_pins_file_is_owed(&unknown, 1, (1920, 1080), None, &mut waiting),
        ColdPinOwed::Nothing,
        "and a file no kind previews is the same press"
    );

    // A page a read is still answering for is a wait whatever the file is: there is no box to lay the file
    // out at yet, and the file is picked up where the read answers (see `measure_waiting` and
    // `MeasuredProbed`).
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

    // A document is the engine's own half of that question: its page does not exist until a reader is asked
    // for it, so the wait is the engine's answer (see `page_is_on_the_way`). The tier is the machine's, and
    // a machine with none has nothing coming — which is the no-window-no-cross above.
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

    // A film nothing has probed: the box is the probe's to answer, so the pin stands on a stand-in and the
    // probe is started here — a cold press is the only road that has no hover to have started one (see
    // `video_probe_due`).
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

    // The probe's answer in hand, and the file is the load: `swap_pinned_media` is what starts the player
    // for it, so a cold pin of a film is a pin of a film (see `pinned_player_is_coming`).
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

    // And the player is the swap's: a film the route hands to a player of its own is a film
    // `start_video_playback` begins there, ffplay stood in here so the answer is the road's rather than this
    // machine's (see `pinned_player_is_coming`).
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

/// **A pin command names its file where a show names its, and the two are not interchangeable.**
/// The cold press's promotion check compares the request `pin_what_is_on_screen` hands back
/// against the file the press named, and that request is a `Pin`: asked through `show_path` it
/// answers nothing, the promotion never fires, and the synthetic hover stands frameless where
/// the pin belongs.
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

/// **A cold pin's stand-in is opaque, so no backdrop ever shows through it.** The window comes
/// up at the press on this frame — a solid fill with the arc in it — and the load's install
/// swaps the real frame in. A transparent stand-in instead stood the band's backdrop (the
/// checkerboard, where that is the setting) in the window for as long as the decode took.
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

/// **A cold pin's box is the pin's own rule, and a picture is the size it is at the share its `Scaling` row
/// names rather than the 36-pixel spinner a hover waits in.**
///
/// `Preview Enabled` off is a run with no hover to have measured a box, and the rule the take-up used to borrow
/// was the hover's: the file fitted into the wedge of screen beside the pointer and, for a file nothing had
/// measured yet, the spinner's own square. A pin stands in the whole of the display's room instead, under its
/// own chrome, so what it is laid out by is `pin_update_box` at `effective_preview_scale` (see `a_cold_pins_box`).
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

    // The file's own size is what a picture is measured at, and the read that answers it is held where the
    // measure would leave it: a test has no thread to wait for (see `picture_box`).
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

    // The room the file is fitted into is the display's less the pin's own chrome, and the file's middle is the
    // middle of it: a fresh pin is placed by the display rather than beside a hand it never had.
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

    // A picture larger than the room is fitted down into it, at the shape it has.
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

/// **A cold page is laid out at the share its `Scaling` row names**, whether it is a page of text or a PDF: a
/// page has no size of its own to be fitted into the pointer's wedge, so the display's room is what the share
/// is of, and `By Screen 75%` is three quarters of the `Fit to Screen` answer.
///
/// The share reaches the cold pin by two roads, and both are the hover's own: a text page's share is the
/// room its measure wraps it to (see `text_box_room`), and a PDF's is the reduction `fit_reduced` puts on
/// the fit (see `a_cold_pins_box`, which fits what the measure answered at `effective_preview_scale`).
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

    // What the measure answers for the page at each share, which is the box the take-up is laid out for
    // (see `text_box`).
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

    // The page has no shape of its own to be fitted into a bound, so what a cold pin gives it is the room
    // the pin has: the page's own box, fitted into the display less the pin's chrome, rather than into the
    // wedge of screen beside a hand (see `pin_keeps_its_box` and `a_cold_pins_box`).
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

    // A PDF is a page with a shape of its own: a fit is that shape at the largest size the room holds, and a
    // reduced fit is three quarters of it.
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

/// **A cold pin of a PDF in Preview Mode is boxed as a shaped page with its chrome over it.**
///
/// A solo pin mode with `Full Mode in Solo Pin Mode` off starts a fresh document pin as the fast
/// single page this app draws itself — the Preview Mode `a_cold_pins_kind_of` anticipates as a
/// `Pdf` page — so the box a cold press measures has to use that same mode: the chrome floats
/// over the page (the whole display is the page's room) and the page's own 3:4 shape fits it.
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

/// **A film whose probe has not answered raises no window**, and what is asked for is the probe: the box a cold
/// pin stands at is the one the file really has, and the spinner the probe answers with is no box at all (see
/// `a_cold_pins_shape` and `a_cold_pins_file_is_owed`).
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

/// **A cold pin refused for want of a shape gives back the mode a repin noted for it.**
///
/// The repin deadline's fallback notes the mode and asks for the cold road
/// (`PreviewMessage::PinCold`); where the file still owes its box, `take_up_a_cold_pin`
/// refuses at its shape check, before the take-up that would take the note
/// (`begin_a_take_up`) is ever reached — and the `PinCold` arm, inline in the loop,
/// cannot be stood up here, so this test stands the note, the refusal, and the refusal's
/// own clear (now made in `take_up_a_cold_pin` at the shape check and in the arm on the
/// same refusal) in that order, honestly at the helper level. What follows the clear is
/// the assertion that matters: the next ordinary pin reads the setting, not the mode
/// the refused repin noted.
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

    // The refusal road's clear (see `take_up_a_cold_pin` and the `PinCold` arm).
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

/// **A press of the pin key is one window, however many times it is pressed.** With a pin up — standing, or
/// put away as its bubble — the press is about the window that is there, and a cold take-up of the file under
/// the hand would be a second window built over the first, a tick after it was built (see
/// `a_cold_press_raises_a_window`). It is the one window there is, so the answer is about the pin and not
/// about the file: nothing of the press reaches the take-up at all.
#[test]
fn a_cold_press_raises_no_second_window_over_one_that_is_up() {
    let _room = the_room_to_itself();

    // The pin is process-wide, so what the tests beside this one left standing is put down first.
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

/// **An owed promotion is never owed for ever.** Past the grace it falls back only where
/// nothing still says a wait is running — a slow conversion is still promoted off its own
/// frame, never hurried onto the cold road — and past the hard deadline it falls back
/// whatever still says waiting, which is the state a wedged pending load, measure or page
/// left the ask in, gating every later press behind it. The deadline stays clear of the
/// longest wait a hover is given, so a merely slow conversion settles before it.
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

/// **A fresh press supersedes both owed promotions, and either alone.** The ask a press
/// arrives under is let go of where the press is drained, so the press is answered afresh
/// rather than dropped at the gate the ask stands at: after a mode swap's end and a close,
/// a wedged repin or cold ask left standing would otherwise eat the next press, and every
/// one after it, whole (loop-local state, so this is the helper the loop asks, at helper
/// level).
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

/// **A cold press with nothing on screen takes one synthetic-hover road in every mode and
/// gate combination that may raise a pin.** In `Both` with the hover gate off and the pin
/// gate standing — the toggle key's hover-only press — the gates that decide whether a press
/// invokes a pin are the same as solo pin mode's: no config predicate splits the press onto
/// the cold road's opaque stand-in. The loop's road predicate takes only whether anything is
/// on screen (`a_cold_press_raises_a_synthetic_hover`, tested in `event_loop`), so the only
/// split left is an unsettled hover already up.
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

    // `Both` + hover gate off + pin gate on: every target takes the same invoking gates as
    // solo pin mode, with no direct-road carve-out for the hover-only press.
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

    // Both default (both gates on) still allows the cold press and its hover.
    let both_on = AppConfig::default();
    assert!(
        both_on.pin_gate_allows() && both_on.cold_pin_gate_allows() && both_on.hover_gate_allows(),
        "with both gates on both modes allow the press and its hover"
    );

    // Both with the pin gate off, whether the hover gate is on or off, drains no press.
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

    // PinOnly with the pin gate on, hover gate either way, allows the cold press.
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

    // PinOnly with the pin gate off drains no press.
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

    // HoverPromotion promotes only a hover already alive: no cold road.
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

    // HoverOnly never watches the pin key.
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

/// `Pin Mode → Out of Focus → Close` takes a normal pin down on the focus it has just lost, and
/// nothing else on that transition does: not `Nothing`, not a pin that never held the focus (one
/// taken up with the hand still in the listing), not a collapsed pin put away on purpose, and not
/// a detached window. An always-on-top pin is left standing too unless its own `Affect Always On
/// Top` row is ticked. A press outside the pin is the other close rule (see
/// `a_press_elsewhere_closes_the_pin`).
#[test]
fn only_close_closes_a_normal_pin_on_the_focus_it_just_lost() {
    // The gate `Out of Focus → Close` puts in front of a pin: an always-on-top pin needs its own
    // `Affect Always On Top` row, and a detached window is never reached.
    assert!(a_pin_may_close_out_of_focus(true, false, false, false));
    assert!(a_pin_may_close_out_of_focus(true, false, true, true));
    assert!(!a_pin_may_close_out_of_focus(true, false, true, false));
    assert!(!a_pin_may_close_out_of_focus(true, true, false, true));
    assert!(!a_pin_may_close_out_of_focus(false, false, false, true));

    // Close, a standing pin, focused last tick and not now: this is the one answer that closes.
    assert!(a_pin_lost_the_focus(true, true, false, true, false));

    // Nothing: the pin stands whatever the focus did.
    assert!(!a_pin_lost_the_focus(false, true, false, true, false));

    // A pin that never held the focus is not a pin losing it: a pin taken up unfocused is left
    // standing by this transition until a press lands outside ours (see
    // `a_press_elsewhere_closes_the_pin`).
    assert!(!a_pin_lost_the_focus(true, true, false, false, false));

    // A pin that still holds the focus is left where it is.
    assert!(!a_pin_lost_the_focus(true, true, false, true, true));

    // A bubble or a taskbar-minimized pin is away on purpose.
    assert!(!a_pin_lost_the_focus(true, true, true, true, false));

    // No pin is not a pin losing focus.
    assert!(!a_pin_lost_the_focus(true, false, false, true, false));
}

/// A press outside every window of ours closes a normal pin under `Out of Focus → Close` whether
/// or not it ever held the focus: a pin taken up with the hand still in the listing is closed by
/// the click that goes back to the listing, an Explorer toolbar, another program or the desktop,
/// where `Nothing`, a collapsed pin, a detached window and an always-on-top pin its row does not
/// reach are left standing.
#[test]
fn an_outside_press_closes_a_pin_that_never_held_the_focus() {
    // Close, a standing pin, a press counted outside ours: this is the answer that closes.
    assert!(a_press_elsewhere_closes_the_pin(true, true, false, true));

    // Nothing, or a tick with no press outside ours: left standing.
    assert!(!a_press_elsewhere_closes_the_pin(false, true, false, true));
    assert!(!a_press_elsewhere_closes_the_pin(true, true, false, false));

    // A bubble or a taskbar-minimized pin is away on purpose.
    assert!(!a_press_elsewhere_closes_the_pin(true, true, true, true));

    // No pin is not a pin left by a press.
    assert!(!a_press_elsewhere_closes_the_pin(true, false, false, true));
}

/// `Global Mode` reaches a pin that does not hold the keyboard only where the settings allow:
/// an always-on-top pin is immune unless `Affect Always On Top` is ticked, and a detached window
/// is immune whatever the row says.
#[test]
fn global_mode_reaches_an_unfocused_pin_only_where_the_settings_allow() {
    // Plain pin, Global Mode on: reached.
    assert!(global_mode_reaches_the_pin(true, false, false, false));
    // Global Mode off: the pin holds the keyboard for it.
    assert!(!global_mode_reaches_the_pin(false, false, false, true));
    // Always-on-top pin, Affect Always On Top off: not reached.
    assert!(!global_mode_reaches_the_pin(true, false, true, false));
    // Always-on-top pin, Affect Always On Top on: reached.
    assert!(global_mode_reaches_the_pin(true, false, true, true));
    // A detached window is never reached by Global Mode.
    assert!(!global_mode_reaches_the_pin(true, true, false, true));
    assert!(!global_mode_reaches_the_pin(true, true, true, true));
}

/// `Explorer Only` is the same reach as `Global Mode` but limited to a foreground supported
/// listing: an unfocused pin is reached there and only there, and both modes obey `Affect Always
/// On Top` and the detached-window immunity.
#[test]
fn explorer_only_reaches_an_unfocused_pin_only_while_a_listing_is_in_front() {
    use crate::config::config::PinShortcutsMode;

    // Global Mode reaches from anywhere; Explorer Only only from a listing in front, whether or
    // not that listing is followed or has an item focused.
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

    // An always-on-top pin is immune to either mode unless `Affect Always On Top` is on.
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

    // A detached window is never reached by either mode.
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

/// `In-Focus Only` — the default — reaches an unfocused pin only while a supported listing is
/// in front, the pin follows that listing's focused item (`Follow Selection`), and the focus is
/// on an item of the file view rather than the listing's chrome or an empty folder. A detached
/// window and an always-on-top pin without `Affect Always On Top` are still immune.
#[test]
fn in_focus_only_counts_a_followed_listing_item_as_in_focus() {
    use crate::config::config::PinShortcutsMode;

    // No listing in front: not in focus, however the pin follows.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        false,
        true,
        true,
        false,
        false,
        true
    ));
    // A listing in front that the pin does not follow: not in focus.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        false,
        true,
        false,
        false,
        true
    ));
    // A listing in front with the focus on its chrome — address or search bar, toolbar, navigation
    // pane, title bar — or in a folder holding no item: not in focus.
    assert!(!shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        false,
        false,
        false,
        true
    ));
    // A supported listing in front whose focused item the pin follows: in focus.
    assert!(shortcut_reaches_the_pin(
        PinShortcutsMode::InFocusOnly,
        true,
        true,
        true,
        false,
        false,
        true
    ));

    // Always-on-top pin: reached only where `Affect Always On Top` is on.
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

    // A detached window is never reached.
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

/// A pick offered to the `Update Preview` door under `Out of Focus → Close` is still the update
/// that setting asks for, never a close message: a key walking the listing presses nothing, while
/// a mouse press elsewhere is counted by the mouse hook and closes the pin on the tick above (see
/// `update_pinned_preview` and `a_press_elsewhere_closes_the_pin`). A detached window would not
/// be the setting's either; the ordinary pin is the one that matters here.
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
