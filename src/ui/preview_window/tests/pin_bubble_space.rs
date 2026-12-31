use super::*;
use windows::core::w;
use windows::Win32::Foundation::{HWND, LPARAM, RECT, WPARAM};
use windows::Win32::UI::Input::KeyboardAndMouse::GetFocus;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, GetWindow, GetWindowRect, IsIconic, IsWindow, IsWindowVisible,
    SendMessageW, ShowWindow, GW_HWNDPREV, SC_CLOSE, SC_MAXIMIZE, SC_MINIMIZE, SC_RESTORE,
    SW_SHOWNOACTIVATE, WA_ACTIVE, WINDOW_EX_STYLE, WM_ACTIVATE, WM_CLOSE, WM_SYSCOMMAND, WS_CHILD,
    WS_EX_APPWINDOW, WS_EX_LAYERED, WS_POPUP,
};

/// SPACE on a focused bubble toggles playback only for `Video`/`NativeVideo`/`Audio`
/// (`src/ui/preview_window/pin_bubble.rs::bubble_space_toggles`); false for every other kind
/// and `None`.
#[test]
fn space_on_a_focused_bubble_holds_only_a_film_or_a_sound() {
    for kind in [MediaType::Video, MediaType::NativeVideo, MediaType::Audio] {
        assert!(
            bubble_space_toggles(Some(kind)),
            "a {kind:?} bubble has playback for SPACE to hold"
        );
    }

    for kind in [
        MediaType::StaticImage,
        MediaType::Text,
        MediaType::Pdf,
        MediaType::Office,
        MediaType::Unplayable,
    ] {
        assert!(
            !bubble_space_toggles(Some(kind)),
            "a {kind:?} bubble has no playback, so SPACE is not a hold"
        );
    }

    assert!(
        !bubble_space_toggles(None),
        "with nothing on screen SPACE is not a hold either"
    );
}

/// `bubble_click_restores` is true only for an unmoved click on an already-focused bubble
/// (`was_focused && !moved`); the focusing first click stays a bubble so SPACE has a window.
#[test]
fn only_a_click_on_an_already_focused_bubble_puts_the_window_back() {
    assert!(
        bubble_click_restores(true, false),
        "a click on a focused bubble restores it"
    );
    assert!(
        !bubble_click_restores(false, false),
        "the first click only focuses, so the bubble stays up for SPACE"
    );
    assert!(
        !bubble_click_restores(true, true),
        "a drag carries the bubble rather than restoring it"
    );
    assert!(
        !bubble_click_restores(false, true),
        "a drag that also focused carries the bubble too"
    );
}

/// Bubble menu (`bubble_menu_rows(kind, false, true)`): playing kinds open on `Toggle`;
/// `PauseOnMinimize` appears only for playback kinds; the two minimize-place picks always follow;
/// every bubble closes `Detach`, `ToTaskbar`, `Close`, with no `ToBubble`/`Maximize`.
#[test]
fn the_bubble_menu_holds_only_what_has_playback() {
    for kind in [MediaType::Video, MediaType::NativeVideo, MediaType::Audio] {
        assert_eq!(
            bubble_menu_rows(Some(kind), false, true),
            vec![
                BubbleMenuRow::Toggle,
                BubbleMenuRow::NextFile,
                BubbleMenuRow::PreviousFile,
                BubbleMenuRow::Separator,
                BubbleMenuRow::PauseOnMinimize,
                BubbleMenuRow::Separator,
                BubbleMenuRow::MinimizeToBubble,
                BubbleMenuRow::MinimizeToTaskbar,
                BubbleMenuRow::Separator,
                BubbleMenuRow::Detach,
                BubbleMenuRow::ToTaskbar,
                BubbleMenuRow::Close,
            ],
            "a {kind:?} bubble offers the hold first"
        );
    }

    for kind in [Some(MediaType::StaticImage), Some(MediaType::Text), None] {
        assert_eq!(
            bubble_menu_rows(kind, false, true),
            vec![
                BubbleMenuRow::NextFile,
                BubbleMenuRow::PreviousFile,
                BubbleMenuRow::Separator,
                BubbleMenuRow::MinimizeToBubble,
                BubbleMenuRow::MinimizeToTaskbar,
                BubbleMenuRow::Separator,
                BubbleMenuRow::Detach,
                BubbleMenuRow::ToTaskbar,
                BubbleMenuRow::Close,
            ],
            "a {kind:?} bubble offers no hold, only the walk, the two places and the two ways out"
        );
    }
}

/// `bubble_menu_rows(kind, true, settings)`: a standing document kind (`Pdf`/`Office`/`Libre`/
/// `Calibre`) opens on `FullMode` + `Separator` for both `settings` values (chrome and media pages);
/// bubbles and non-document kinds never carry `FullMode`. `bubble_menu_row_label(FullMode)` names
/// the mode a press switches to.
#[test]
fn a_standing_document_pin_opens_on_its_mode() {
    let _room = the_room_to_itself();

    for kind in [
        MediaType::Pdf,
        MediaType::Office,
        MediaType::Libre,
        MediaType::Calibre,
    ] {
        for settings in [true, false] {
            let rows = bubble_menu_rows(Some(kind), true, settings);
            assert_eq!(
                rows[..2],
                [BubbleMenuRow::FullMode, BubbleMenuRow::Separator],
                "a {kind:?} pin's menu opens on the mode over a rule, settings {settings}"
            );
        }
        assert!(
            !bubble_menu_rows(Some(kind), false, true).contains(&BubbleMenuRow::FullMode),
            "a {kind:?} bubble holds no document standing in it, so its menu opens as it always has"
        );
    }

    for kind in [MediaType::StaticImage, MediaType::Video, MediaType::Text] {
        assert!(
            !bubble_menu_rows(Some(kind), true, true).contains(&BubbleMenuRow::FullMode),
            "a {kind:?} pin has no document for the mode to hold"
        );
    }

    // Detached window keeps its mode row live (its own process repins the document; see
    // `src/ui/preview_window/pin_bubble.rs::switch_document_mode` and `bubble_menu_chrome_rows`,
    // which disables only `Detach`).
    let detached = bubble_menu_chrome_rows(Some(MediaType::Pdf), false, true, false, false, true);
    assert!(
        !detached[0].disabled,
        "a detached document pin's mode row is live: its own process takes the document up again"
    );
    let detach_index = detached
        .iter()
        .position(|row| row.label == "Detach Window")
        .expect("a detached window's menu still lists its hand-off row");
    assert!(
        detached[detach_index].disabled,
        "and the hand-off row beside it is still faded"
    );
    let standing = bubble_menu_chrome_rows(Some(MediaType::Pdf), false, true, false, false, false);
    assert!(
        !standing[0].disabled,
        "and a pin of this process's own carries it live"
    );

    // Label follows the standing pin's own mode (`the_pinned_document_is_full`), not the setting;
    // `PdfFullMode::stood_at` sets config + pin mode together, so each mode is asserted here.
    {
        let _full = PdfFullMode::stood_at(true);
        assert_eq!(
            bubble_menu_row_label(BubbleMenuRow::FullMode, false, false),
            "Preview Mode",
            "a pin holding its document whole names the page a press switches to"
        );
    }
    {
        let _preview = PdfFullMode::stood_at(false);
        assert_eq!(
            bubble_menu_row_label(BubbleMenuRow::FullMode, false, false),
            "Full Mode",
            "and a pin standing as the page names the viewer a press switches to"
        );
    }
}

/// `bubble_menu_row_label`: Maximize/Restore, Pause/Play, Next/Previous File, empty `Separator`,
/// `Pause on Minimize` (tray key `tray.pause_on_minimize`), `Minimize to Bubble`/`Taskbar`,
/// `To Bubble`/`To Taskbar`, Close.
#[test]
fn the_bubble_menu_names_what_each_row_will_do() {
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Maximize, false, false),
        "Maximize",
        "the caption's maximize is named for what it will do"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Maximize, false, true),
        "Restore",
        "and for the other way it will do it once the window is maximized"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Toggle, true, false),
        "Pause",
        "a hold on playing media pauses it"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Toggle, false, false),
        "Play",
        "a hold on held media lets it go"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::NextFile, true, false),
        "Next File",
        "the walk forward is the file after this one"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::PreviousFile, false, false),
        "Previous File",
        "and the walk back the one before it"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Separator, true, false),
        "",
        "a rule carries nothing: there is nothing on one to read"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::PauseOnMinimize, true, false),
        "Pause on Minimize",
        "the switch is spelled the way the tray spells it"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::MinimizeToBubble, true, false),
        "Minimize to Bubble",
        "the place a minimize can put the pin is named for it"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::MinimizeToTaskbar, false, false),
        "Minimize to Taskbar",
        "and so is the other"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::ToBubble, true, false),
        "To Bubble",
        "the bubble a pin still standing is put away into is named for it, the way the taskbar is"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::ToTaskbar, true, false),
        "To Taskbar",
        "the stand-in is the taskbar's, not the tray's"
    );
    assert_eq!(
        bubble_menu_row_label(BubbleMenuRow::Close, false, false),
        "Close",
        "the way out is a close"
    );
}

/// `bubble_menu_chrome_rows` paints the same rows in `bubble_menu_rows` order with
/// `bubble_menu_row_label` labels for the playback state: the painted panel cannot disagree with
/// the rows a press answers.
#[test]
fn the_painted_menu_carries_the_rows_the_press_answers() {
    let painted: Vec<String> =
        bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false)
            .iter()
            .map(|row| row.label.clone())
            .collect();
    assert_eq!(
        painted,
        vec![
            "Pause",
            "Next File",
            "Previous File",
            "",
            "Pause on Minimize",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Taskbar",
            "Close"
        ],
        "a playing sound's menu pauses first"
    );

    let painted: Vec<String> =
        bubble_menu_chrome_rows(Some(MediaType::Video), false, false, true, false, false)
            .iter()
            .map(|row| row.label.clone())
            .collect();
    assert_eq!(
        painted,
        vec![
            "Play",
            "Next File",
            "Previous File",
            "",
            "Pause on Minimize",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Taskbar",
            "Close"
        ],
        "a held film's menu lets it go"
    );

    let painted: Vec<String> =
        bubble_menu_chrome_rows(Some(MediaType::Text), true, false, true, false, false)
            .iter()
            .map(|row| row.label.clone())
            .collect();
    assert_eq!(
        painted,
        vec![
            "Next File",
            "Previous File",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Taskbar",
            "Close"
        ],
        "a page's menu offers only the walk, the two places and the two ways out"
    );
}

/// CONTRACT: `bubble_menu_popup` forces `MenuArrow::None`. `menu_popup_from_point` derives an arrow
/// side from `menu_flyout_tier` geometry alone (`src/text/pin_chrome/menu.rs`), but
/// `bubble_menu_row_mark` never yields `MenuMark::Door`, so no row — Close included — draws a
/// flyout arrow.
#[test]
fn the_bubble_menu_points_no_arrow_at_any_row() {
    let rows = bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false);
    let popup = bubble_menu_popup((0, 44), 500, 500, 96, &rows);
    assert_eq!(
        popup.arrow,
        pin_chrome::MenuArrow::None,
        "no row of the bubble's menu opens anything"
    );
}

/// CONTRACT: `MinimizeToBubble`/`MinimizeToTaskbar` are one radio group (`PinMinimizeTo` stored in
/// `config.pin_minimize_to`, written by the tray's `Pin Mode → Minimize` rows and
/// `set_pin_minimize_to`): exactly one row carries `MenuMark::Bullet`, matching `pin_minimize_to()`
/// at menu build time.
#[test]
fn exactly_one_of_the_two_minimize_picks_carries_the_disc() {
    let _target = PinMinimizeToPutBack::put(PinMinimizeTo::Taskbar);

    let rows = bubble_menu_chrome_rows(Some(MediaType::Text), false, false, true, false, false);
    let marked: Vec<&str> = rows
        .iter()
        .filter(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet))
        .map(|row| row.label.as_str())
        .collect();
    assert_eq!(
        marked,
        ["Minimize to Taskbar"],
        "the place a minimize puts the pin is the one the disc is on, and it is alone"
    );

    let _target = PinMinimizeToPutBack::put(PinMinimizeTo::Bubble);
    let rows = bubble_menu_chrome_rows(Some(MediaType::Text), false, false, true, false, false);
    let marked: Vec<&str> = rows
        .iter()
        .filter(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet))
        .map(|row| row.label.as_str())
        .collect();
    assert_eq!(
        marked,
        ["Minimize to Bubble"],
        "and the other pick has it where the setting names the other place"
    );
}

/// `PauseOnMinimize` mark comes from `bubble_pause_on_minimize(kind)`: `Video`/`NativeVideo` read
/// `config.pin_pause_video`, `Audio` reads `config.pin_pause_audio`; kinds without playback carry
/// no row.
#[test]
fn the_pause_switch_carries_the_check_of_the_kind_it_stands_for() {
    let _room = the_room_to_itself();
    let _switches = PausePreviewSettings::stood_at(false, true);

    let film = bubble_menu_chrome_rows(Some(MediaType::Video), false, false, true, false, false);
    let row = film
        .iter()
        .position(|row| row.label == "Pause on Minimize")
        .expect("a film's bubble carries the switch");
    assert!(
        matches!(film[row].mark, pin_chrome::MenuMark::Check(false)),
        "the video's switch is off, so the film's row is unchecked"
    );

    let sound = bubble_menu_chrome_rows(Some(MediaType::Audio), false, false, true, false, false);
    let row = sound
        .iter()
        .position(|row| row.label == "Pause on Minimize")
        .expect("a sound's bubble carries the switch");
    assert!(
        matches!(sound[row].mark, pin_chrome::MenuMark::Check(true)),
        "the audio's switch is on, so the sound's row is checked"
    );

    let page = bubble_menu_chrome_rows(Some(MediaType::Text), false, false, true, false, false);
    assert!(
        page.iter().all(|row| row.label != "Pause on Minimize"),
        "a page's bubble has no playback for a minimize to hold"
    );
}

/// CONTRACT: `restore_pin` of a pin collapsed into a bubble the hand never carried
/// (`PIN_BUBBLE_CARRIED == false`) returns the pin at its pre-collapse box and size (`left_at`,
/// `(320, 240)`).
///
/// WHY: `placed_pin_box` anchors a carried restore at the bubble centre, and the bubble sits on the
/// restored window's minimize button (`pinned_minimize_box` -> `bubble_box`); placing every restore
/// beside it walked the pin sideways on each collapse/restore and shrank it against the screen edge.
#[test]
fn a_pin_restored_from_a_bubble_that_was_never_carried_comes_back_at_its_own_box() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);

    // Bubble stands at (700, 500), not at `left_at`: a restore that placed the window beside the
    // bubble would leave a different box.
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            700,
            500,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    let left_at = (100, 80, 420, 320);
    let mut pin = overlay_pin(left_at, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);

    restore_pin(&a_restored_window(), PinRestore::Pressed);

    let restored = pin_state().and_then(|pinned| {
        pinned
            .pin()
            .map(|pin| (pin.collapsed, pin.content, pin.window_size()))
    });
    assert_eq!(
        restored,
        Some((false, left_at, (320, 240))),
        "a window placed beside the bubble would be a different box, and a pin put back up is the \
         window that went down"
    );

    // SAFETY: the window is this test's own; the app's globals and pin state are restored below.
    unsafe {
        let _ = DestroyWindow(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    stand_pin(previous_pin);
}

/// CONTRACT: `restore_pin` clears `PIN_BUBBLE_CARRIED` on every restore; a second restore after the
/// hand moves the window returns at that window box, not beside the hidden bubble.
///
/// WHY: `PIN_BUBBLE_CARRIED` used to be cleared only by bubble teardown, never by `restore_pin`, so
/// a dragged bubble restored, hand-moved and re-minimized came back beside the bubble old place.
#[test]
fn a_pin_restored_twice_keeps_the_box_the_hand_last_left_it_at() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);

    // SAFETY: test-owned window, created and destroyed under `the_room_to_itself` (one pin test at a time).
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            700,
            500,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    let left_at = (100, 80, 420, 320);
    let mut pin = overlay_pin(left_at, PinChrome::always());
    pin.collapsed = true;
    stand_pin(Some(pin));
    PIN_BUBBLE_CARRIED.store(true, Ordering::Release);

    restore_pin(&a_restored_window(), PinRestore::Pressed);

    let carried_box = pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content));
    assert_ne!(
        carried_box,
        Some(left_at),
        "a carried bubble is the place the hand asked for, so the window is placed beside it"
    );
    assert!(
        !PIN_BUBBLE_CARRIED.load(Ordering::Acquire),
        "every restore answers the carried claim"
    );

    // Hand moves and re-collapses the window: a later restore must come back to this box.
    let moved_to = (600, 200, 900, 440);
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            pin.content = moved_to;
            pin.collapsed = true;
        }
    }

    restore_pin(&a_restored_window(), PinRestore::Pressed);

    let restored =
        pin_state().and_then(|pinned| pinned.pin().map(|pin| (pin.collapsed, pin.content)));
    assert_eq!(
        restored,
        Some((false, moved_to)),
        "a restore with no carried bubble leaves the window where the hand last put it"
    );

    // SAFETY: the window is this test's own; the app's globals and pin state are restored below.
    unsafe {
        let _ = DestroyWindow(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    stand_pin(previous_pin);
}

/// Flush DWM composition (`DwmFlush`) so a just-asked band placement settles before z-order is read.
/// WHY: band/order updates are asynchronous; reading `stands_over`/`window_holds_the_topmost_band`
/// straight after a placement races the compositor (the same window reads both ways across calls).
unsafe fn settle_z_order() {
    let _ = DwmFlush();
}

/// Whether `above` is over `below` in the live z-order: walks `GetWindow(GW_HWNDPREV)` from `below`
/// toward the top and asks the desktop, not the app's intended placement.
///
/// # Safety
/// Both handles are windows of this test's or of this app's own; the walk only reads z-order.
unsafe fn stands_over(above: HWND, below: HWND) -> bool {
    let mut walk = GetWindow(below, GW_HWNDPREV);
    while let Ok(window) = walk {
        if window == above {
            return true;
        }
        if window.is_invalid() {
            break;
        }
        walk = GetWindow(window, GW_HWNDPREV);
    }

    false
}

/// UNIT: screen px. Off-screen origin (`-32000`, far outside any display) for this file's test
/// windows, so nothing the suite creates is visible or hit-testable.
const NOWHERE: i32 = -32000;

/// Hidden 320x240 `STATIC` popup at `NOWHERE`, owned by the test.
///
/// # Safety
/// Caller must `DestroyWindow` the returned handle.
unsafe fn a_window_of_the_tests_own() -> HWND {
    CreateWindowExW(
        WINDOW_EX_STYLE::default(),
        w!("STATIC"),
        w!(""),
        WS_POPUP,
        NOWHERE,
        NOWHERE,
        320,
        240,
        None,
        None,
        None,
        None,
    )
    .expect("a window of the test's own")
}

/// 320x240 `STATIC` child of `frame` at `NOWHERE`, standing in for a Shell view inside a folder
/// frame: a press inside a listing lands on such a child, and
/// `src/shell/window_classes.rs::the_frame_of` maps it to the frame to lower behind.
///
/// # Safety
/// Caller must `DestroyWindow` the returned child (`DestroyWindow` on `frame` also destroys it).
unsafe fn a_window_inside(frame: HWND) -> HWND {
    CreateWindowExW(
        WINDOW_EX_STYLE::default(),
        w!("STATIC"),
        w!(""),
        WS_CHILD,
        NOWHERE,
        NOWHERE,
        320,
        240,
        frame,
        None,
        None,
        None,
    )
    .expect("a window inside another")
}

/// Test fixture: a pin window put away in its bubble, with another test window opened over it
/// (`Pin Mode → Always on Top` off) — the state a restore is asked in. Returns
/// `(pin_hwnd, in_front)`.
///
/// `in_front` is created after the pin window, so it starts over the pin and still exists after the
/// restore: a pin that came back at the hidden window's place would sit underneath it.
///
/// CONTRACT: caller holds `the_room_to_itself()` and restores `PREVIEW_HWND`,
/// `config.pin_always_on_top`, `PIN_BUBBLE_HWND`, `PIN_BUBBLE_CARRIED` and the pin state.
///
/// GOTCHA: `pin_hwnd` is `WS_EX_LAYERED`; `show_pinned_window` gates a down window on its paint
/// reaching it (`render_pinned_preview_at` -> `UpdateLayeredWindow`, layered windows only). A
/// suite window (`a_window_of_the_suite`) is unusable here: `SetLayeredWindowAttributes` makes
/// `UpdateLayeredWindow` fail on it until the layered bit is cleared and re-set
/// (`src/ui/preview_window/pin_chrome_strips.rs`).
///
/// # Safety
/// Caller must `DestroyWindow` both returned windows.
unsafe fn a_pin_put_away_into_its_bubble() -> (HWND, HWND) {
    let pin_hwnd = CreateWindowExW(
        WS_EX_LAYERED,
        w!("STATIC"),
        w!(""),
        WS_POPUP,
        NOWHERE,
        NOWHERE,
        320,
        240,
        None,
        None,
        None,
        None,
    )
    .expect("a window of the test's own, layered");
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    let in_front = a_window_of_the_tests_own();
    let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
    assert!(
        stands_over(in_front, pin_hwnd),
        "the window opened after the pin's is the one in front of it"
    );

    // Fixture config: Always On Top off.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    // Bubble-collapsed pin: no bubble HWND held, not carried, pin window hidden below.
    PIN_BUBBLE_HWND.store(0, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);
    let mut pin = overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    );
    pin.collapsed = true;
    stand_pin(Some(pin));
    let _ = ShowWindow(pin_hwnd, SW_HIDE);
    assert!(
        !IsWindowVisible(pin_hwnd).as_bool(),
        "a pin put away into its bubble has no window on the screen"
    );

    (pin_hwnd, in_front)
}

/// CONTRACT: `restore_pin(window, PinRestore::Pressed)` of a collapsed pin with `Always On Top` off
/// leaves its window above `in_front` and records `set_focusable(true)`, `set_foreground`,
/// `set_focus` in that order (`pin_take_focus`).
///
/// WHY: the regression was a bubble click restoring the window behind the foreground window.
/// `restore_pin` asked only for a place (`HWND_TOP` off screen, `HWND_NOTOPMOST` otherwise) and an
/// ordinary raised window loses to the activation the hide left in front. A press on the bubble is
/// the user naming the window, so `PinRestore::Pressed` -> `pin_take_focus` brings it to the front
/// and gives it the caret.
#[test]
fn a_pin_brought_back_by_a_press_on_its_bubble_comes_back_in_front_and_takes_the_keyboard() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);
    let before = pin_always_on_top();

    // SAFETY: test-owned windows created and destroyed under the pin-test room (`let _room`).
    let (pin_hwnd, in_front) = unsafe { a_pin_put_away_into_its_bubble() };

    // Pin-window calls are recorded (`RecordedPinWindow`), not executed: a test must not put a real
    // window in front of the user. Z-order is read on the real window because `restore_pin` shows
    // the handle the app holds (`PREVIEW_HWND`).
    let window = RecordedPinWindow::new(pin_hwnd.0 as isize);
    restore_pin(&window, PinRestore::Pressed);

    assert!(
        !pin_is_collapsed(),
        "the restore is what puts the pin back up"
    );
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a pin the bubble brought back is put above the windows the user had in front of it: what a \
         hide leaves behind is a place at the bottom of the z-order, and a showing that asks for the \
         place a window already has is a pin that comes back behind everything"
    );
    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: true },
            PinWindowCall::SetForeground,
            PinWindowCall::SetFocus,
        ],
        "the window the press brought back is made focusable again — the collapse made it \
         non-activating — and is then brought to the front and given the caret"
    );

    // SAFETY: both windows are this test's own; the app's globals, pin state and config are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
        close_pin_taskbar();
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: tray `Restore Pin Mode Window` (`tray.pin_restore`) on a collapsed pin restores via
/// `restore_pin(window, PinRestore::Pressed)` — same road as a bubble press: window visible, above
/// `in_front`, calls `set_focusable(true)`, `set_foreground`, `set_focus` in order
/// (`restore_the_pin_from_the_tray`).
///
/// WHY `Pressed`, not `Update`: the user named this pin, so it takes the front and caret.
#[test]
fn the_trays_restore_row_brings_a_pin_that_is_away_back_in_front_with_the_keyboard() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);
    let before = pin_always_on_top();

    // SAFETY: test-owned windows created and destroyed under the pin-test room (`let _room`).
    let (pin_hwnd, in_front) = unsafe { a_pin_put_away_into_its_bubble() };

    // `RecordedPinWindow` records the focus/foreground calls instead of executing them (see the
    // bubble press test).
    let window = RecordedPinWindow::new(pin_hwnd.0 as isize);
    restore_the_pin_from_the_tray(&window);

    assert!(
        !pin_is_collapsed(),
        "the row is what puts a pin that was away back up"
    );
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "and the window it stands in is back on the screen"
    );
    // SAFETY: both windows are this test's own; `DwmFlush` only flushes composition.
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "the pin comes back over the windows the user had in front of it: a row that only put the \
         window up would leave it under everything opened while it was away"
    );
    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: true },
            PinWindowCall::SetForeground,
            PinWindowCall::SetFocus,
        ],
        "the window the row brought back is made focusable again — the collapse made it \
         non-activating — and is then brought to the front and given the caret"
    );

    // SAFETY: both windows are this test's own; the app's globals, pin state and config are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
        close_pin_taskbar();
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: tray `Restore Pin Mode Window` on a pin that is up (not collapsed) brings it forward
/// and gives it the keyboard without re-laying it out: `pin.content` stays `left_at`, calls are
/// `set_focusable(true)`, `set_foreground`, `set_focus` (`restore_the_pin_from_the_tray`).
///
/// Covers an on-screen pin that is not the foreground: `Always On Top` off leaves it behind the
/// window the user moved to, and Show Desktop puts it down with everything else. Neither is a
/// collapse; the file, playhead and box stay as the user left them.
#[test]
fn the_trays_restore_row_brings_a_pin_that_is_up_in_front_and_takes_the_keyboard() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let before = pin_always_on_top();

    // SAFETY: test-owned windows made under the pin-test room (`let _room`); destroyed below.
    let (pin_hwnd, in_front) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let in_front = a_window_of_the_tests_own();
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
        assert!(
            stands_over(in_front, pin_hwnd),
            "the window opened after the pin's is the one in front of it"
        );
        (pin_hwnd, in_front)
    };

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    let left_at = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    stand_pin(Some(overlay_pin(left_at, PinChrome::always())));

    let window = RecordedPinWindow::new(pin_hwnd.0 as isize);
    restore_the_pin_from_the_tray(&window);

    assert!(
        !pin_is_collapsed(),
        "a pin that was up is not collapsed by the row that brings it forward"
    );
    assert_eq!(
        pin_state().and_then(|pinned| pinned.pin().map(|pin| pin.content)),
        Some(left_at),
        "and it is not laid out again: the box the user gave it is the box it comes forward in"
    );
    // SAFETY: both windows are this test's own; `DwmFlush` only flushes composition.
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "the pin is put over the window the user had moved on to"
    );
    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: true },
            PinWindowCall::SetForeground,
            PinWindowCall::SetFocus,
        ],
        "and the caret follows the window up, which is what makes the pin answer the arrows at once"
    );

    // SAFETY: both windows are this test's own; the app's globals, pin state and config are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
        close_pin_taskbar();
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: `restore_pin(window, PinRestore::Key)` of a collapsed pin restores it without taking
/// focus (`window.calls()` empty): the listing keeps the keyboard.
///
/// The key is pressed over the listing the file is picked in; a restore that took the caret would
/// take the listing the user is stepping through with it (`PinRestore::Key`).
#[test]
fn a_pin_brought_back_by_its_key_leaves_the_keyboard_in_the_listing() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);
    let before = pin_always_on_top();

    // SAFETY: test-owned windows created and destroyed under the pin-test room (`let _room`).
    let (pin_hwnd, in_front) = unsafe { a_pin_put_away_into_its_bubble() };

    let window = RecordedPinWindow::new(pin_hwnd.0 as isize);
    restore_pin(&window, PinRestore::Key);

    assert!(!pin_is_collapsed(), "the key is what puts the pin back up");
    assert_eq!(
        window.calls(),
        Vec::new(),
        "a pin brought back by its key asks nothing of the window: the listing keeps the keyboard"
    );

    // SAFETY: both windows are this test's own; the app's globals, pin state and config are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
        close_pin_taskbar();
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: with `Update Preview` + `Move to Top` on and `Always On Top` off,
/// `bring_a_put_away_pin_back(&pinned_path())` restores a bubble-collapsed stand-in pin onto the
/// named file: pin up and visible, bubble hidden (`showing_bubble_window()` is `None`), window above
/// `in_front`, not in the topmost band, focus still not on the pin (`GetFocus() != pin_hwnd`).
///
/// WHY: a collapsed pin has no window in a band, so the update's front-row used to do nothing and
/// the file swapped into the hidden pin behind the bubble. A bubble holds a listing pick in
/// `pin_bubble_pick` (`src/ui/preview_window/event_loop.rs::run_preview_window`) until it is asked
/// back; this road is the update asking for it.
///
/// XREF: own-window-pin counterpart:
/// `src/ui/preview_window/tests/pin_taskbar_window.rs::an_update_brings_a_pin_put_away_into_the_taskbar_back_on_top`.
/// This test uses a stand-in pin (`pin_stands_in_its_own_window(false)`, drawn in `PREVIEW_HWND`);
/// the split is deliberate (both pin kinds × both away forms: bubble/taskbar). For a stand-in pin
/// `show_pinned_window` raises only with `HWND_TOP` (refused without foreground); the post-restore
/// `raise_pinned_preview` -> `put_pin_at_the_front` band flip puts it over the foreground window
/// (`bring_a_put_away_pin_back`).
#[test]
fn an_update_brings_a_pin_put_away_into_its_bubble_back_on_top() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    let previous_carried = PIN_BUBBLE_CARRIED.load(Ordering::Acquire);
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);
    let updates = CONFIG
        .lock()
        .map(|config| config.pin_update_enabled)
        .unwrap_or(true);

    // SAFETY: test-owned windows created and destroyed under the pin-test room (`let _room`); the
    // stand-in is closed first so the collapse is a bubble one, not a taskbar button from an earlier
    // test.
    let (pin_hwnd, in_front) = unsafe { a_pin_put_away_into_its_bubble() };
    unsafe { close_pin_taskbar() };
    pin_stands_in_its_own_window(false);

    // Stand-in bubble window on the desktop: this test's own window, since the real bubble is
    // painted on the loop thread.
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            NOWHERE,
            NOWHERE,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    // SAFETY: test-owned window; it is shown unactivated. Visible matters:
    // `showing_bubble_window().is_some()` is what reads the pin as bubble-collapsed, not taskbar.
    unsafe {
        let _ = ShowWindow(bubble, SW_SHOWNOACTIVATE);
    }
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);
    assert!(
        showing_bubble_window().is_some(),
        "the pin is put away behind a bubble standing on the desktop, which is the state an update is          answered from"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_update_enabled = true;
        config.pin_update_move_to_top = true;
    }

    assert!(
        an_update_brings_a_put_away_pin_back(),
        "with `Move to Top` on, an update is the pin coming forward — and a pin that is away has          nothing to bring forward but itself"
    );
    let on_the_pin = pinned_path().expect("the file the pin is showing");
    assert!(
        bring_a_put_away_pin_back(&on_the_pin),
        "so the pin the update names a file for is the pin that comes back up"
    );

    assert!(!pin_is_collapsed(), "the pin is up again");
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "and the window it stands in is back on the screen"
    );
    assert!(
        showing_bubble_window().is_none(),
        "the bubble goes with it: a bubble and the window it stands for are never both on the screen"
    );
    // SAFETY: both windows are this test's own; `DwmFlush` only flushes composition.
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "the pin is put in front of the windows opened over it, which is the one thing an update owes          a pin it brings forward"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "and no band is kept for it: `Pin Mode → Always on Top` is the only thing that keeps a pin over          other programs"
    );
    // SAFETY: `GetFocus` only reads this thread's focus window; the compare touches no foreign state.
    assert_ne!(
        unsafe { GetFocus() },
        pin_hwnd,
        "and the keyboard stays in the listing the file was picked in: a pick is a step of a walk with          the arrows as often as it is a click, and a restore that took the focus would end that walk at          the first file"
    );

    // SAFETY: both windows are this test's own; the app's globals, pin state and config are restored below.
    unsafe {
        let _ = DestroyWindow(bubble);
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
        close_pin_taskbar();
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    PIN_BUBBLE_CARRIED.store(previous_carried, Ordering::Release);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
        config.pin_update_enabled = updates;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: `a_pin_may_hold_the_front` = `pinned && !always_on_top && !collapsed && move_to_top`,
/// the one gate for the arrival band hold (`hold_the_band_for_the_arrival`) and the front debt
/// (`arm_pin_to_the_front` -> `PIN_FRONT_OWED`: take-up, pick, press behind pin, swap ready).
/// `Always On Top` owns its band; a restore does not arm the debt.
///
/// WHY one gate: a road asking its own copy could arm one half and not the other.
#[test]
fn a_pin_may_hold_the_front_asks_one_gate_for_the_arrival_and_the_arm() {
    assert!(
        a_pin_may_hold_the_front(true, false, false, true),
        "an ordinary pin that is up may hold the front"
    );
    assert!(
        !a_pin_may_hold_the_front(false, false, false, true),
        "a pin that is not up holds nothing"
    );
    assert!(
        !a_pin_may_hold_the_front(true, true, false, true),
        "an Always On Top pin already owns its band"
    );
    assert!(
        !a_pin_may_hold_the_front(true, false, true, true),
        "a collapsed pin has no window in any band"
    );
    assert!(
        !a_pin_may_hold_the_front(true, false, false, false),
        "and with Move To Top off a pin owes nothing to the front"
    );
}

/// CONTRACT: `a_pin_follows_a_listing(!always_on_top, updates, move_to_top)` is true only for all
/// three settings; `a_following_pin_holds_the_band(collapsed, follows, front_is_ours)` additionally
/// requires the pin up and the front a listing it may cover (`pin_holds_the_band_to_follow`).
///
/// The rule takes its facts as arguments because a test process cannot choose the foreground window.
/// The desktop check then raises a following pin into the topmost band (neither a listing's
/// activation nor a popup like Everything's tooltip goes over it) and releases it once the rule
/// stops holding.
#[test]
fn a_preview_update_keeps_the_band_for_the_listing_it_follows() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_FOLLOWING_BAND.swap(false, Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let updates = pin_update_enabled();
    let move_to_top = pin_update_move_to_top();

    // The three settings: Always On Top, Update Preview, Move to Top.
    assert!(
        a_pin_follows_a_listing(false, true, true),
        "a pin that is not Always On Top, with `Update Preview` on and `Move to Top` on, follows \
         the listing the user is in"
    );
    assert!(
        !a_pin_follows_a_listing(true, true, true),
        "and one that is Always On Top holds its band for the setting rather than for a listing: a \
         flag saying otherwise would have the tick give back a band that was never taken for one"
    );
    assert!(
        !a_pin_follows_a_listing(false, false, true)
            && !a_pin_follows_a_listing(false, true, false),
        "and neither switch of `Update Preview` on its own is a pin that follows anything"
    );

    // The place the user is in: band kept only while the front is a listing the pin may cover; any
    // other program in front would be a pin over the program the user chose.
    assert!(
        a_following_pin_holds_the_band(false, true, true),
        "a pin that follows a listing, up rather than in its bubble, keeps the band while the user \
         is in that listing"
    );
    assert!(
        !a_following_pin_holds_the_band(true, true, true),
        "a pin that is a bubble has no window in any band"
    );
    assert!(
        !a_following_pin_holds_the_band(false, true, false),
        "and a program of the user's own in front is no place for that band"
    );
    assert!(
        !a_following_pin_holds_the_band(false, false, true),
        "nor is it taken by a pin that follows nothing"
    );

    // Desktop answer: with the rule true, `raise_pinned_preview` leaves the pin in the topmost band
    // (the order neither activation nor a listing's popup goes over).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_enabled = true;
        config.pin_update_move_to_top = true;
    }
    let pin_hwnd = unsafe { a_window_of_the_tests_own() };
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    PIN_FOLLOWING_BAND.store(true, Ordering::SeqCst);
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the raise of a pin that holds a band for its listing leaves the pair in the topmost band, \
         which is the one order a listing's activation and its tooltips cannot be put over"
    );

    // Move to Top off + no press debt (`None`): the tick clears `PIN_FOLLOWING_BAND` and returns the
    // pin to `HWND_NOTOPMOST` — a pin with `Always On Top` off must not stay over every program. The
    // press debt is the clock that bounds a following band (`settle_the_following_band`).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_update_move_to_top = false;
    }
    unsafe { settle_the_following_band(None, Instant::now()) };
    unsafe { settle_z_order() };
    assert!(
        !PIN_FOLLOWING_BAND.load(Ordering::SeqCst),
        "a pin whose `Move to Top` row is off follows nothing, and the band it was holding is not \
         its own to keep"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "and the band given back is the pin in the ordinary one again, below the window the user is \
         in rather than over it"
    );

    // SAFETY: the window is this test's own; every global and config written here is restored below.
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_FOLLOWING_BAND.store(previous_band, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_enabled = updates;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: a no-file press (`lower_pinned_preview(hwnd, listing)`) puts an ordinary pin behind
/// the press's window (click in the tree, toolbar or row gap), clears `PIN_FRONT_OWED` and the
/// following band; `Always On Top` keeps its setting band and its debt (early return).
///
/// The decision is asserted through `pin_holds_the_front()`, not read from z-order: holding the band
/// is this app's decision; where the pin lands is the desktop's (`stands_over`,
/// `GetWindowLongPtrW(GWL_EXSTYLE)`).
#[test]
fn a_press_that_picks_no_file_puts_the_pin_back_behind_the_listing() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // SAFETY: both windows are this test's own, opened off-screen (`NOWHERE`). `in_front` is made
    // after the pin, so it starts over it — the listing in the arrangement the press is read in.
    let (pin_hwnd, in_front) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let in_front = a_window_of_the_tests_own();
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
        (pin_hwnd, in_front)
    };

    // Pin up and on screen, `Always On Top` off.
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // A pick arms the front (`PIN_FRONT_OWED`) and raises; the press that follows names no file.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a pick puts the pin at the front of the ordinary band, over the listing it is answering"
    );
    assert!(
        !pin_holds_the_front(),
        "and it holds no band for it: the topmost one is the setting's, and this pin's is off"
    );

    unsafe { lower_pinned_preview(pin_hwnd, in_front) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the pin goes back behind the window the press was made in, which is what a click that \
         picked no file is answered with"
    );
    // SAFETY: read-only ex-style query on this test's own live window.
    let lowered_style = unsafe { GetWindowLongPtrW(pin_hwnd, GWL_EXSTYLE) } as u32;
    assert_eq!(
        lowered_style & WS_EX_TOPMOST.0,
        0,
        "a pin put back is in the ordinary band, so the listing's next activation answers for it"
    );
    assert!(
        !pin_holds_the_front(),
        "and it no longer owes the front: the next press decides it again"
    );

    // A later pick raises the pin again; a no-file press must not leave it behind for good.
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a later pick raises the pin again"
    );

    // Repeat: the next no-file press lowers it again (pick -> work in listing -> pick).
    unsafe { lower_pinned_preview(pin_hwnd, in_front) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the band given back is the pin back behind the listing"
    );
    assert!(!pin_holds_the_front(), "and the cycle can be made again");

    // GOTCHA: a band taken for the listing it follows is no answer to a no-file press either. With
    // `Update Preview` and `Move to Top` on and `Always On Top` off, the raise takes the band for
    // the answer a click is owed; the no-file press ends it and puts the pin behind the listing as
    // for a pin that follows nothing (`lower_pinned_preview` clears `PIN_FOLLOWING_BAND`; see also
    // `settle_the_following_band`).
    let previous_band = PIN_FOLLOWING_BAND.swap(true, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        pin_holds_the_front(),
        "a raise in the listing it follows takes the band for the press's answer"
    );
    unsafe { lower_pinned_preview(pin_hwnd, in_front) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "and a press that named no file puts the pin behind that listing all the same"
    );
    assert!(
        !pin_holds_the_front(),
        "the band the raise took goes back with the press that ended it"
    );
    PIN_FOLLOWING_BAND.store(previous_band, Ordering::SeqCst);

    // `Always On Top` on: a no-file press gives back nothing (early return in `lower_pinned_preview`).
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    assert!(
        pin_holds_the_front(),
        "a pin that is Always On Top owes the front whether or not a press raised it"
    );
    PIN_FRONT_OWED.store(true, Ordering::SeqCst);
    unsafe { lower_pinned_preview(pin_hwnd, in_front) };
    assert!(
        PIN_FRONT_OWED.load(Ordering::SeqCst),
        "a press that names no file is not the listing's answer while Always On Top is on"
    );

    // SAFETY: both windows are this test's own; the app's globals and config are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: with `Always On Top` off and `Update Preview` on, `Move to Top` off stops only
/// `raise_pinned_preview` from raising on an update; a no-file press (`lower_pinned_preview`) still
/// puts the ordinary pin behind the press window.
///
/// WHY: the press road used the published `PIN_FOLLOWS_THE_LISTING` (on with `Update Preview`) and
/// deferred to the pick road, while `lower_pinned_preview` asked `Move To Top` and refused the
/// no-pick press — the pin stayed over Explorer with `Always On Top` off (see
/// `a_pin_follows_the_listings_picks` and
/// `src/shell/explorer_hook/window_state.rs::the_pick_road_answers`).
#[test]
fn a_press_puts_an_ordinary_pin_behind_with_update_preview_on_and_move_to_top_off() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_FOLLOWING_BAND.swap(false, Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let updates = pin_update_enabled();
    let move_to_top = pin_update_move_to_top();

    // SAFETY: both windows are this test's own, off-screen (`NOWHERE`). The listing is made first
    // and the pin after it, so the pin starts over the listing the press is made in.
    let (listing, pin_hwnd) = unsafe {
        let listing = a_window_of_the_tests_own();
        let pin_hwnd = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        (listing, pin_hwnd)
    };
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_enabled = true;
        config.pin_update_move_to_top = false;
    }
    assert!(
        pin_update_enabled() && !pin_update_move_to_top(),
        "the setting this test is about: Update Preview on and Move to Top off"
    );
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "the pin stands over the listing the press is made in"
    );

    // Move to Top off: an update swaps the file where the pin stands; the raise is a no-op.
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "with the row off an update does not raise the pin"
    );

    // No-file press road (tree/toolbar/gap click): lowering puts the ordinary pin behind the press
    // window.
    unsafe { lower_pinned_preview(pin_hwnd, listing) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(listing, pin_hwnd) },
        "a press that names no file puts the pin behind the listing, with Move To Top off as with it on"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "and the pin is an ordinary window: Always On Top is off"
    );
    assert!(
        !pin_holds_the_front(),
        "and it holds no band for the listing it follows, because Move To Top is off"
    );

    // SAFETY: both windows are this test's own; the app's globals and config are restored below.
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
        let _ = DestroyWindow(listing);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_FOLLOWING_BAND.store(previous_band, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_enabled = updates;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: `a_pin_follows_the_listings_picks(pin_up, updates, detached)` = `pin_up && updates &&
/// !detached`; `Move To Top` is not asked.
///
/// WHY: the press road treats a press in a followed listing as a pick — the pin is shown where it
/// stands (lowering first is the flash this fact prevents), and with `Move To Top` off the pick no
/// longer raises it back (`src/shell/explorer_hook/window_state.rs::the_pick_road_answers`).
#[test]
fn a_pin_follows_the_listings_picks_with_move_to_top_off() {
    assert!(
        a_pin_follows_the_listings_picks(true, true, false),
        "a pin that is up, with Update Preview on, is shown the listing's picks whatever Move To Top says"
    );
    assert!(
        !a_pin_follows_the_listings_picks(false, true, false),
        "a pin that is not up follows nothing"
    );
    assert!(
        !a_pin_follows_the_listings_picks(true, false, false),
        "and neither does one whose Update Preview is off"
    );
    assert!(
        !a_pin_follows_the_listings_picks(true, true, true),
        "nor a window of its own: a detached window follows no listing"
    );
}

/// CONTRACT: `lower_pinned_preview(hwnd, child)` resolves a press on a listing child (`view`) to
/// the frame via `src/shell/window_classes.rs::the_frame_of` and places the pin behind the frame; a
/// child is no place in the z-order to put a top-level pin behind.
///
/// Covers clicks inside the file view (tree, row gap, list); a title-bar click already names the
/// frame.
#[test]
fn a_press_inside_the_listing_puts_the_pin_behind_the_whole_window() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // SAFETY: every window here is this test's own, off-screen (`NOWHERE`). The frame is made first
    // and the pin after it, so the pin starts in front of the listing it follows.
    let (frame, view, pin_hwnd) = unsafe {
        let frame = a_window_of_the_tests_own();
        let view = a_window_inside(frame);
        let pin_hwnd = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(frame, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        (frame, view, pin_hwnd)
    };

    // Pin up and on screen, `Always On Top` off.
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // Pick raise: pin over the listing, the state the press lands in.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, frame) },
        "an update puts the pin at the front of the ordinary band, over the listing it follows"
    );

    // Press on the child (`view`): the pin goes behind the frame, not behind the child.
    unsafe { lower_pinned_preview(pin_hwnd, view) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(frame, pin_hwnd) },
        "a press read off a child of the listing puts the pin behind the listing whole, not behind a \
         child no window can be placed under"
    );
    assert!(
        !pin_holds_the_front(),
        "and the pin no longer owes the front: the next press decides it again"
    );

    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, frame) },
        "a later pick raises the pin again"
    );

    // SAFETY: every window is this test's own; the app's globals and config are restored below.
    unsafe {
        let _ = DestroyWindow(view);
        let _ = DestroyWindow(pin_hwnd);
        let _ = DestroyWindow(frame);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: `player_insert_after()` (`src/ui/preview_window/video_playback.rs`) derives the
/// film's z-order anchor from `pinned()` and `pin_always_on_top()` only: no pin -> `HWND_TOPMOST`;
/// pin + `Always On Top` -> `HWND_TOPMOST`; ordinary-band pin -> `PREVIEW_HWND`; pin with no window
/// -> `HWND_NOTOPMOST`.
///
/// WHY: asking `pin_holds_the_front()` put a demoted pin's film (a foreign player window re-placed
/// each tick) back into the topmost band: pin behind the listing while its picture stayed over
/// every program on the desktop. `PIN_FRONT_OWED`/`PIN_FOLLOWING_BAND` are not consulted.
#[test]
fn a_film_goes_under_its_pin_and_holds_the_band_only_with_none() {
    use windows::Win32::UI::WindowsAndMessaging::{HWND_NOTOPMOST, HWND_TOPMOST};

    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    let pin_hwnd = unsafe { a_window_of_the_tests_own() };
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // No pin: a hover's film takes the topmost band (nothing of this app's stands over it).
    stand_pin(None);
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    assert_eq!(
        player_insert_after(),
        HWND_TOPMOST,
        "a hover's film holds the band: there is no pin standing over it, and an ordinary window \
         activated over the film is a picture with the desktop showing through the band"
    );

    // Pin up with the front given back (the state a no-file press leaves).
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    assert!(
        !pin_holds_the_front(),
        "the front is the press's to give back, and this is the state it leaves"
    );
    assert_eq!(
        player_insert_after(),
        pin_hwnd,
        "a pin that has given the front back still stands over its film: the place below it is \
         what takes the film out of the topmost band, and without it the picture of a pin behind \
         the listing covers every program on the desktop"
    );

    // `player_insert_after` ignores `pin_holds_the_front`/`PIN_FRONT_OWED`: same answer in either
    // band.
    assert_eq!(
        player_insert_after(),
        pin_hwnd,
        "the film goes under the pin in either band: the caption and the transport bar are drawn \
         into the band over it, and the press on the picture is the pin's"
    );

    // Pin with no window yet: nothing for the film to go under.
    PREVIEW_HWND.store(0, Ordering::SeqCst);
    assert_eq!(
        player_insert_after(),
        HWND_NOTOPMOST,
        "a film with no pin to go under is put in the ordinary band rather than over the desktop"
    );
    PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);

    // `Always On Top` on: pin and film hold the topmost band.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    assert_eq!(
        player_insert_after(),
        HWND_TOPMOST,
        "a pin that is Always On Top holds its band whatever any press said, and its film holds \
         the band under it"
    );

    // SAFETY: the window is this test's own; the app's globals and config are restored below.
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// CONTRACT: `pid_is_the_previews(pid)` is true for this process's pid and the published player's
/// `VIDEO_PID`, false for 0 and any other pid.
///
/// WHY: the foreground watch (`foreground_is_ours`) asks this to tell "user moved to another
/// program" from "one of ours". A film is drawn by ffplay/mpv, so a process-id-only check read the
/// pin's own film as somebody else's and lowered the pin behind it — pin out of the topmost band
/// with the picture left over it.
#[test]
fn a_window_of_the_player_is_a_window_of_the_preview() {
    // `VIDEO_PID` is process-global: take the pin-test room (`the_room_to_itself` ->
    // `PIN_TESTS_ONE_AT_A_TIME`).
    let _room = the_room_to_itself();
    let previous_pid = VIDEO_PID.swap(0, Ordering::SeqCst);

    // pid 0 is what a failed query leaves; it must never read as the preview's own.
    assert!(!pid_is_the_previews(0), "a pid of nothing is no answer");

    assert!(
        pid_is_the_previews(std::process::id()),
        "this app's own windows are the preview being used, which is what the watch is about"
    );

    let player = 4242;
    VIDEO_PID.store(player, Ordering::SeqCst);
    assert!(
        pid_is_the_previews(player),
        "and so is the player's window: the film is the pin's media band, not a program the user \
         went to work in"
    );
    assert!(
        !pid_is_the_previews(player + 1),
        "while another program in front still is somebody else's, which is the whole of what the \
         watch demotes the pin for"
    );

    VIDEO_PID.store(previous_pid, Ordering::SeqCst);
}

/// CONTRACT: while `PIN_FRONT_OWED` holds and `now < until`, `keep_pin_at_the_front` keeps the debt
/// and re-raises a pin the listing's activation put behind it; a no-file press
/// (`lower_pinned_preview`) clears the debt, and the next call drops it (`*owed = None`) without
/// re-raising.
#[test]
fn a_pin_raised_for_a_pick_answers_for_the_front_while_the_grace_lasts() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // SAFETY: both windows are this test's own, off-screen (`NOWHERE`). `in_front` is made after the
    // pin, so it starts over it — the listing in the arrangement the press is read in.
    let (pin_hwnd, in_front) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let in_front = a_window_of_the_tests_own();
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
        (pin_hwnd, in_front)
    };

    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // A pick raises the pin (`arm_pin_to_the_front` -> `PIN_FRONT_OWED`, then the raise) into the
    // ordinary band only: with `Always On Top` off `pin_holds_the_front()` stays false.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pin_hwnd, false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a pick's raise puts the pin at the front of the ordinary band"
    );
    assert!(
        !pin_holds_the_front(),
        "and it holds no band for it: the topmost one is the setting's, and this pin's is off"
    );

    // GOTCHA: the click that made the pick activates the listing after the raise, putting the
    // listing back over the pin. The grace must keep answering while `PIN_FRONT_OWED` holds — with
    // `Always On Top` off as much as on: asking the band (`pin_holds_the_front`) ended the grace on
    // its first tick and left every pick behind the listing (`keep_pin_at_the_front`).
    //
    // `foreground` is passed as the pin itself: the press is read before the click reaches the
    // listing, so the window the user is in is still the pin and the activation is yet to land.
    let mut owed = Some(PinFrontOwed {
        until: Instant::now() + PIN_RAISE_GRACE,
        band_until: Instant::now() + PIN_RAISE_GRACE,
        listing: in_front,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), pin_hwnd) };
    assert!(
        owed.is_some(),
        "a pick's grace keeps answering while the debt stands, with `Always On Top` off"
    );

    // The click lands: the listing activates over the pin; the grace answers with the raise so the
    // picked pin is what the user sees.
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            in_front,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the activation the click ends in is the listing over the pin"
    );
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), in_front) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "the grace raises the pin back over the listing the click activated"
    );

    // No-file press: gives the band back; the grace it began is asked again and dropped rather than
    // raising the pin over the listing.
    unsafe { lower_pinned_preview(pin_hwnd, in_front) };
    unsafe { settle_z_order() };
    assert!(
        !pin_holds_the_front(),
        "a press that names no file gives the front back"
    );
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "and leaves the pin behind the listing"
    );
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), in_front) };
    assert!(
        owed.is_none(),
        "a grace a press has ended is dropped rather than asked about on every tick after it"
    );
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the grace does not put the pin back over the listing the press took it behind"
    );

    // A grace that has run out (now >= until) is dropped the same way, so a pick is not answered for forever.
    arm_pin_to_the_front();
    let mut owed = Some(PinFrontOwed {
        until: Instant::now(),
        band_until: Instant::now(),
        listing: in_front,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), in_front) };
    assert!(owed.is_none(), "a grace that has run out is dropped");

    // SAFETY: both windows are this test's own; the globals and config written above are restored below.
    unsafe {
        let _ = DestroyWindow(in_front);
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// Own-window pin answers the listing's activation after a pick's raise, like the stand-in kinds.
///
/// WHY: the click reaches this app before the listing (press read off the mouse hook and posted), so the
/// pick's raise runs once — own-window pin takes and gives back the band — and the listing's own activation
/// then puts the listing back over the pin. Stand-in kinds already answered that via the pick grace
/// (`a_pin_raised_for_a_pick_answers_for_the_front_while_the_grace_lasts`); a picture pin (own window) did
/// not, so every file picked after the raise stayed behind the listing.
///
/// The grace asks the desktop where the two windows stand (`keep_pin_at_the_front`); its raise is the band
/// taken and given back (`take_the_band_and_give_it_back`), not held, so with `Always On Top` off the pin
/// stays an ordinary window the next click can put behind.
#[test]
fn a_pick_chases_the_listing_when_the_activation_lands_after_its_raise() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin and its listing: two test-owned windows off-screen (`NOWHERE`); the pin stands in its
    // own window rather than in the loop's `PREVIEW_HWND`.
    let (pin_hwnd, listing) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        (pin_hwnd, listing)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // The pick's raise, made once: the pin comes over the listing it answers.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "a pick's raise puts the pin over the listing it answers"
    );

    // The activation reaches the listing: it goes over the pin. With `Always On Top` off no band is held to
    // keep it out.
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            listing,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(listing, pin_hwnd) },
        "the activation the click ends in is the listing over the pin"
    );

    // The pick's grace answers that activation: pin back over the listing, whichever window the pin stands in.
    let mut owed = Some(PinFrontOwed {
        until: Instant::now() + PIN_RAISE_GRACE,
        band_until: Instant::now() + PIN_RAISE_GRACE,
        listing,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pinned_window(), &mut owed, Instant::now(), listing) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "the grace brings the pin back over the listing the click activated"
    );

    // SAFETY: both windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A pick's press holds the pin over the listing until the click that made the pick has activated it: the
/// activation is never a moment the listing stands over the pin (the flash the user reported).
///
/// WHY: the click reaches this app before the listing, so the press's ordinary raise lands before the
/// activation; the activation then puts the listing in front of the ordinary band, over the pin, and the
/// grace answers a tick later — long enough to see the listing through the pin (`STATIC_PIN_WAIT_MS` plus
/// the paint the pick's own file costs before that tick). A topmost window is not one an activation can be
/// put over, so the band is held for that one click. It is given back on the press's clock (`band_until` =
/// press + `PIN_RAISE_GRACE`), never on the foreground's word (`raise_pinned_preview`,
/// `keep_pin_at_the_front`, `give_the_band_back`).
#[test]
fn a_pick_holds_the_pin_over_the_listing_until_the_click_activates_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_BAND_HELD.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin and its listing: two test-owned windows off-screen.
    let (pin_hwnd, listing) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        (pin_hwnd, listing)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // Press read off the hook before the click reaches the listing: raise with `keep_the_band` holds the
    // topmost band instead of giving it straight back.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    PIN_BAND_HELD.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), true) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the press holds the band until the click it answers has landed"
    );

    // The click lands: the listing is activated in front of the ordinary band. The pin is not in it, so
    // nothing the activation does puts the listing over the pin.
    unsafe {
        let _ = SetWindowPos(
            listing,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "the pin the user picked a file for is never a window the listing's activation covers"
    );

    // GOTCHA: the click landing is not the band's signal to go. Windows sets the foreground before raising
    // the window it names; releasing on "listing is now foreground" would hand the pin to a raise still on
    // its way (listing over pin for a tick = the flash). The band's deadline is measured from the press.
    let pressed = Instant::now();
    let mut owed = Some(PinFrontOwed {
        until: pressed + PIN_RAISE_GRACE,
        band_until: pressed + PIN_RAISE_GRACE,
        listing,
        arriving: false,
    });
    unsafe {
        keep_pin_at_the_front(
            pin_hwnd,
            &mut owed,
            pressed + Duration::from_millis(1),
            listing,
        )
    };
    unsafe { settle_z_order() };
    assert!(
        owed.is_some(),
        "the pick is still owed while the press's grace has time on it"
    );
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "and the band is not given back on the activation's word: the foreground is set before the window it names is raised"
    );

    // On the press's clock (now = press + `PIN_RAISE_GRACE`) the band goes back with the pin over the
    // listing: front of the ordinary band, not behind the window the user went on working in.
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, pressed + PIN_RAISE_GRACE, listing) };
    unsafe { settle_z_order() };
    assert!(
        owed.is_none(),
        "the front the band was held for is answered, and the debt goes with it"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the band is the setting's again: with `Always On Top` off the next click puts the pin behind it"
    );
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "and giving the band back leaves the pin the window over the listing it followed"
    );

    // SAFETY: both windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A band held for a pick goes back behind the window the user moved to.
///
/// The grace answers one click; an activation that never lands where expected (user gone to another
/// program, listing closed under the click, press naming no file) is no licence to leave the pin over the
/// program chosen — with `Always On Top` off that is what the setting forbids.
///
/// WHY behind the foreground and not `HWND_NOTOPMOST` alone: `HWND_NOTOPMOST` leaves the pin at the front
/// of the ordinary band, over the window the user just moved to — the fault the hold fixed, one program
/// along. `give_the_band_back` puts it below that window (`where_the_band_goes_back`, `lower_pinned_preview`).
#[test]
fn a_band_held_for_a_pick_goes_back_behind_the_window_the_user_moved_to() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_BAND_HELD.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin, the listing its click was made in, and the program the user went to: three test-owned
    // windows off-screen.
    let (pin_hwnd, listing, moved_to) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        let moved_to = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(moved_to, SW_SHOWNOACTIVATE);
        (pin_hwnd, listing, moved_to)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // The press holds the band; the user is then in another program — the one the pin's hold put it over.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    PIN_BAND_HELD.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), true) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the press holds the band until the click it answers has landed"
    );

    // The grace runs out with the user elsewhere: the band goes back and the pin lands behind that window,
    // not over it.
    let mut owed = Some(PinFrontOwed {
        until: Instant::now(),
        band_until: Instant::now(),
        listing,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), moved_to) };
    unsafe { settle_z_order() };
    assert!(
        owed.is_none(),
        "a grace that has run out is dropped, whatever held the band"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "a band held for a pick is never the band the pin keeps"
    );
    assert!(
        unsafe { stands_over(moved_to, pin_hwnd) },
        "and the pin goes behind the program the user moved to, not over it"
    );

    // SAFETY: all three windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(moved_to);
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A pick's own placement keeps the band the press held (`band_place()` reads `PIN_BAND_HELD`).
///
/// WHY: between the press and the click's activation the pick is installed (read, decoded, shown), and the
/// show places the window the way every placement asks — `band_place()`. When that answer ignored a held
/// band (written for a pin that owes nothing), every pick put its own window back in the ordinary band
/// milliseconds before the listing's activation landed over it: Explorer over the pin for a tick (arrow-key
/// walks have no press to hold anything).
#[test]
fn a_picks_own_placement_keeps_the_band_the_press_held() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_BAND_HELD.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin and the listing the click was made in: two test-owned windows off-screen.
    let (pin_hwnd, listing) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        (pin_hwnd, listing)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // Press read before the click reaches the listing: the band is held.
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    PIN_BAND_HELD.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), true) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the press holds the band until the click it answers has landed"
    );

    // The pick is installed while the click is still on its way: the window is placed through `band_place()`,
    // the question a show puts to the band.
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            band_place(),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "a pick's own placement is no band given back: what holds the band outlives the show"
    );

    // The click lands after it: the listing is activated; nothing of it can go over the pin.
    unsafe {
        let _ = SetWindowPos(
            listing,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "the pin the user picked a file for is never a window the listing's activation covers"
    );

    // SAFETY: both windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A band the desktop did not give is no band to give back; the pick's front stays owed and is chased.
///
/// GOTCHA: the desktop can answer a band assignment as made and leave the window where it was (see
/// `raise_pinned_preview`, which re-asks from outside the band for that reason). A hold never applied is no
/// hold: the pick's own placement lands in the ordinary band, the activation covers the pin, and the release
/// on the press's clock finds nothing to give back (`give_the_band_back` returns at
/// `!window_holds_the_topmost_band`). Dropping the debt there would leave the pin behind the listing for the
/// rest of the walk — the fault the grace exists for. So the debt keeps the pick's own clock and is answered
/// the way a stand-in's is: pin raised over the listing, band taken and given back, no band kept.
#[test]
fn a_pick_whose_band_the_desktop_did_not_give_is_still_owed_the_front() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_BAND_HELD.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin and its listing, both in the ordinary band: the hold is owed but never taken (answered,
    // not applied).
    let (pin_hwnd, listing) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        let _ = SetWindowPos(
            pin_hwnd,
            HWND_NOTOPMOST,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        (pin_hwnd, listing)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }
    assert!(
        unsafe { !window_holds_the_topmost_band(pin_hwnd) },
        "the window the band was asked of and not given is no window in the topmost band"
    );

    // The click lands while the band is not the desktop's: the listing goes over the pin (the flash, on a
    // take that did not take).
    unsafe {
        let _ = SetWindowPos(
            listing,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        settle_z_order();
    }
    assert!(
        unsafe { stands_over(listing, pin_hwnd) },
        "the activation the band was meant to answer covers the pin it was not given for"
    );

    // Late-file road: `extend_pin_front_owed` moved `until` on, `band_until` stays at press + `PIN_RAISE_GRACE`.
    // `PIN_BAND_HELD` is set (as the press road set it) though the desktop never applied the band.
    let pressed = Instant::now();
    let mut owed = Some(PinFrontOwed {
        until: pressed + PIN_RAISE_GRACE + PIN_RAISE_GRACE,
        band_until: pressed + PIN_RAISE_GRACE,
        listing,
        arriving: false,
    });
    arm_pin_to_the_front();
    PIN_BAND_HELD.store(true, Ordering::SeqCst);
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, pressed + PIN_RAISE_GRACE, listing) };
    unsafe { settle_z_order() };
    assert!(
        owed.is_some(),
        "a band that was never the desktop's to give back leaves the pick's front still owed"
    );
    assert!(
        unsafe { stands_over(pin_hwnd, listing) },
        "and the answer is the pin over the file the user picked, not the pin left behind the listing"
    );
    assert!(
        unsafe { !window_holds_the_topmost_band(pin_hwnd) },
        "while the answer is owed the chase keeps no band: this is the stand-in kinds' road, taken and given back"
    );

    // SAFETY: both windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// INVARIANT: `extend_pin_front_owed` raises `until` only (max with `now + PIN_RAISE_GRACE`), never lowers
/// it and never moves `band_until` (`PinFrontOwed`).
#[test]
fn an_arrivals_debt_is_never_shortened_by_a_late_file() {
    let pressed = Instant::now();
    let listing = HWND(ptr::null_mut());
    let mut owed = Some(PinFrontOwed {
        until: pressed + A_PRESS_BAND_IS_HELD_FOR,
        band_until: pressed + PIN_RAISE_GRACE,
        listing,
        arriving: true,
    });
    let arrival_until = owed.expect("an arrival debt to extend").until;
    let band_until = owed.expect("an arrival debt to extend").band_until;

    extend_pin_front_owed(&mut owed);
    let owed = owed.expect("the arrival debt is still owed");
    assert_eq!(
        owed.until, arrival_until,
        "the arrival's long clock is not cut down to a pick's grace"
    );
    assert_eq!(
        owed.band_until, band_until,
        "and the band's own grace stays where the arrival set it"
    );
    assert!(owed.arriving, "the debt is still the arrival hold");
}

/// A band held for a pick goes back on the press's own clock, however long the file it names takes to arrive.
///
/// WHY: the hold answers one click; a click that never brings the listing to the front (folder closed under
/// it, frame the press was read in never activated) must not keep the pin over every program for as long as
/// files are stepped through. The grace is extended and the hold is not: a late update extends the debt by
/// another `PIN_RAISE_GRACE` (`extend_pin_front_owed`) so the pin still comes back on that file, while
/// extending the band would hold the pin over the user's programs as long as the hand keeps moving.
#[test]
fn a_band_held_for_a_pick_is_given_back_on_the_presss_own_clock() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let previous_band = PIN_BAND_HELD.load(Ordering::SeqCst);
    let previous_window = pin_real_window::real_pin_window();
    let previous_own = pin_is_its_own_window();
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // Own-window pin, the listing its click was made in, and the program the user is in while the named file
    // is still being read.
    let (pin_hwnd, listing, elsewhere) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let listing = a_window_of_the_tests_own();
        let elsewhere = a_window_of_the_tests_own();
        PREVIEW_HWND.store(listing.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(listing, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(elsewhere, SW_SHOWNOACTIVATE);
        (pin_hwnd, listing, elsewhere)
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    let pressed = Instant::now();
    PIN_FRONT_OWED.store(false, Ordering::SeqCst);
    PIN_BAND_HELD.store(false, Ordering::SeqCst);
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), true) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the press holds the band until the click it answers has landed"
    );

    // The pick's file read outlasts the press's grace: the debt's `until` is extended
    // (`extend_pin_front_owed`), the hold's `band_until` is not. The tick at press + `PIN_RAISE_GRACE` gives
    // the band back to the program the user is in, whatever the file still costs.
    let mut owed = Some(PinFrontOwed {
        until: pressed + PIN_RAISE_GRACE,
        band_until: pressed + PIN_RAISE_GRACE,
        listing,
        arriving: false,
    });
    extend_pin_front_owed(&mut owed);
    let owed = owed.expect("a pick's grace is still owed for the file on its way");
    let still_owed = owed.until;
    unsafe {
        let _ = SetWindowPos(
            elsewhere,
            HWND_TOP,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    unsafe {
        keep_pin_at_the_front(
            pin_hwnd,
            &mut Some(owed),
            pressed + PIN_RAISE_GRACE + Duration::from_millis(1),
            elsewhere,
        )
    };
    unsafe { settle_z_order() };
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "a hold is measured from the press, not from the last update a file cost"
    );
    assert!(
        still_owed > pressed + PIN_RAISE_GRACE,
        "while the answer itself was owed for longer than the press's own grace"
    );
    assert!(
        unsafe { stands_over(elsewhere, pin_hwnd) },
        "and the band going back is the pin behind the program the user went to, not over it"
    );

    // SAFETY: all three windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(elsewhere);
        let _ = DestroyWindow(listing);
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    PIN_BAND_HELD.store(previous_band, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A pick's grace answers only the listing its click was made in, never a second listing put over the pin.
///
/// WHY: another listing over the pin is the user having gone to another folder, not the answer this grace
/// owes; raising over the window chosen would be a pin with `Always On Top` off standing over it — what that
/// setting must never do (`PinFrontOwed`).
#[test]
fn a_pick_answers_only_the_listing_its_click_was_made_in() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();

    // The pin's window (stored in `PREVIEW_HWND`), the listing the pick was made in, and the second listing
    // moved to inside the grace: three test-owned windows off-screen.
    let (pin_hwnd, picked_in, moved_to) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let picked_in = a_window_of_the_tests_own();
        let moved_to = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(picked_in, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(moved_to, SW_SHOWNOACTIVATE);
        (pin_hwnd, picked_in, moved_to)
    };
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // The pin stands over the listing the pick was made in; the second listing comes over the pin (a click
    // into it would activate it, and it is not a window the pin follows). Placed rather than activated:
    // `SetForegroundWindow` is another process's to call on this one.
    unsafe {
        let _ = SetWindowPos(
            picked_in,
            pin_hwnd,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        let _ = SetWindowPos(
            pin_hwnd,
            moved_to,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(moved_to, pin_hwnd) },
        "another listing is over the pin, which is where a click into it puts it"
    );
    assert!(
        unsafe { stands_over(pin_hwnd, picked_in) },
        "with the pin still standing over the listing the pick was made in"
    );

    // The grace asks about the picked listing (which the pin stands over): nothing is raised, so the window
    // the user went to keeps its front and the owed pick stays owed for the listing it answers.
    arm_pin_to_the_front();
    let mut owed = Some(PinFrontOwed {
        until: Instant::now() + PIN_RAISE_GRACE,
        band_until: Instant::now() + PIN_RAISE_GRACE,
        listing: picked_in,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), moved_to) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(moved_to, pin_hwnd) },
        "the grace does not raise the pin over a window the pick's click was never made in"
    );
    assert!(
        owed.is_some(),
        "and the front the pick owes is still owed for the listing it answers"
    );

    // SAFETY: every window is this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(moved_to);
        let _ = DestroyWindow(picked_in);
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
    }
    stand_pin(previous_pin);
}

/// A pick whose listing is closed inside its grace is answered for nothing: the debt ends and nothing raises.
///
/// WHY: a destroyed `HWND` is non-null (`is_invalid()` is false), so the z-order walk for it finds nothing
/// and would have the grace raise the pin over whatever window the user moved to — what `Always On Top` off
/// must never do; the debt left standing would also hold the band until `until`
/// (`keep_pin_at_the_front`, `PinFrontOwed`).
#[test]
fn a_pick_whose_listing_is_gone_answers_for_nothing() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let always_on_top = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // The pin's window (stored in `PREVIEW_HWND`), the listing the press was made in (destroyed at once), and
    // the window moved to after closing it.
    let (pin_hwnd, closed_listing, moved_to) = unsafe {
        let pin_hwnd = a_window_of_the_tests_own();
        let closed_listing = a_window_of_the_tests_own();
        let moved_to = a_window_of_the_tests_own();
        PREVIEW_HWND.store(pin_hwnd.0 as isize, Ordering::SeqCst);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(closed_listing, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(moved_to, SW_SHOWNOACTIVATE);
        let _ = DestroyWindow(closed_listing);
        (pin_hwnd, closed_listing, moved_to)
    };
    stand_pin(Some(overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    )));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }

    // The user's window (`moved_to`) stands over the pin.
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            moved_to,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(moved_to, pin_hwnd) },
        "the window the user moved to stands over the pin"
    );

    // The grace still carries the closed listing (no longer a window): nothing is raised and the debt goes
    // with it.
    arm_pin_to_the_front();
    let mut owed = Some(PinFrontOwed {
        until: Instant::now() + PIN_RAISE_GRACE,
        band_until: Instant::now() + PIN_RAISE_GRACE,
        listing: closed_listing,
        arriving: false,
    });
    unsafe { keep_pin_at_the_front(pin_hwnd, &mut owed, Instant::now(), moved_to) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(moved_to, pin_hwnd) },
        "the grace raises nothing for a listing that is no longer a window"
    );
    assert!(
        owed.is_none(),
        "and the front a closed listing was owed goes with it"
    );

    // SAFETY: every window is this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(moved_to);
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = always_on_top;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// A press naming no file lowers an own-window pin behind the press's window; an update still owes the
/// front and raises it the one way Windows allows a background process.
///
/// WHY the lowering is the app's: the Shell puts an ordinary window behind the one a click activates, but a
/// click in the already-active window reorders nothing. Explorer is foreground while the user works in it,
/// so a press on its toolbar, tree or the gap between rows left the pin over the listing it follows — beside
/// every other program covering the pin. A press naming no file is the listing being worked in, not a file
/// picked, and lowers the pin behind that window (`PreviewMessage::PinNoPick`). Recoverable: the pin's own
/// window is click-activatable, so a click on the pin brings it back (`pin_set_focusable`). A desktop press
/// arrives as no window (`event_loop` maps `Progman`/`WorkerW` to null): nothing to go behind, so no change.
///
/// WHY the raise is the rest of what is left of the stand-in kinds: `HWND_TOP` is refused to a process not in
/// the foreground, so the band is taken for the moment the pin comes forward over the listing and given
/// straight back. With `Always On Top` on the band is the setting's on either road; with `Update Preview →
/// Move To Top` off the pin is left where the user's own clicks put it.
#[test]
fn a_pin_that_is_a_window_of_its_own_goes_behind_the_press_and_comes_forward_on_an_update() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_front = PIN_FRONT_OWED.load(Ordering::SeqCst);
    let before = pin_always_on_top();
    let move_to_top = CONFIG
        .lock()
        .map(|config| config.pin_update_move_to_top)
        .unwrap_or(true);

    // The pin's own window and the window this loop holds are two different windows: forced raises that used
    // the loop's handle moved the wrong window (see `pinned_window`).
    let (in_front, pin_hwnd) = unsafe {
        let in_front = a_window_of_the_tests_own();
        let pin_hwnd = a_window_of_the_tests_own();
        let _ = ShowWindow(in_front, SW_SHOWNOACTIVATE);
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        (in_front, pin_hwnd)
    };
    PREVIEW_HWND.store(in_front.0 as isize, Ordering::SeqCst);
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));

    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "the window made after the other stands over it"
    );

    // What a pick leaves: the pin at the front of the ordinary band over the listing it follows.
    arm_pin_to_the_front();
    unsafe { raise_pinned_preview(pinned_window(), false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a pick leaves the pin over the listing it answers"
    );

    // No window to go behind (a desktop press arrives as `HWND(null)`): nothing is asked — the bottom of the
    // desktop's own list is below the wallpaper, so a pin sent there can never be clicked back. The owed front
    // ends here, as for stand-in kinds: a no-pick press answers the listing whether or not it can name where
    // the listing is.
    assert!(
        PIN_FRONT_OWED.load(Ordering::SeqCst),
        "the pick armed the front this press answers"
    );
    unsafe { lower_pinned_preview(pinned_window(), HWND(ptr::null_mut())) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a press with no window to go behind leaves the pin where it is"
    );
    assert!(
        !PIN_FRONT_OWED.load(Ordering::SeqCst),
        "and the front it owed is given up: nothing is left ticking to raise it back"
    );

    // The press naming no file (toolbar, tree, gap between rows): the pin goes behind the window the press was
    // made in — the listing being worked in. The handle passed is the pin's own (`pinned_window`), not the
    // loop's `PREVIEW_HWND`: lowering the loop's window moves a window nobody sees.
    arm_pin_to_the_front();
    unsafe { lower_pinned_preview(pinned_window(), in_front) };
    unsafe { settle_z_order() };
    assert_eq!(
        unsafe { GetWindow(pin_hwnd, GW_HWNDPREV) }.ok(),
        Some(in_front),
        "a press that names no file puts the pin directly behind the window it was made in"
    );
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "which is the listing over it, not the bottom of anybody's list"
    );
    assert!(
        !PIN_FRONT_OWED.load(Ordering::SeqCst),
        "and the front a pick owed is given back with it"
    );
    // SAFETY: the ex-style is read off this test's own window only. `WS_EX_NOACTIVATE` must stay clear on a
    // pin's own window whatever road runs (`pin_set_focusable` returns early for `!focusable` on the real pin
    // window); the bit is the hover/bubble's, whose press is not the pin's, and this lowering road runs on
    // every press naming no file.
    assert_eq!(
        unsafe { GetWindowLongPtrW(pin_hwnd, GWL_EXSTYLE) } as u32 & WS_EX_NOACTIVATE.0,
        0,
        "and it stays one a click may activate: the press that put it behind is one a click on the \
         pin takes it back out of"
    );

    // Raise with `Always On Top` on: `raise_pinned_preview` is a no-op for an own-window pin. The setting's
    // band is put on by the show, not taken and given back by a raise.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    assert!(!unsafe { window_holds_the_topmost_band(pin_hwnd) });
    unsafe { raise_pinned_preview(pinned_window(), false) };
    unsafe { settle_z_order() };
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "the band is the setting's, put on when the pin is shown, and not taken by a raise"
    );

    // Update with `Always On Top` off and `Move to Top` on: the pin is brought over the window it follows —
    // what `HWND_TOP` cannot do for a background process (`raise_pinned_preview`). The listing is put over the
    // pin first, where a pick leaves it.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
        config.pin_update_move_to_top = true;
    }
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            in_front,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the listing is over the pin before the update answers it"
    );
    unsafe { raise_pinned_preview(pinned_window(), false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "an update brings a pin that is a window of its own over the listing it was behind"
    );
    assert!(
        !unsafe { window_holds_the_topmost_band(pin_hwnd) },
        "and the band is given straight back: with `Always On Top` off the next click on another window \
         puts the pin behind it, exactly as any window behaves"
    );

    // With the row off, an update leaves the pin where the user's own clicks put it.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_update_move_to_top = false;
    }
    unsafe {
        let _ = SetWindowPos(
            pin_hwnd,
            in_front,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
    unsafe { settle_z_order() };
    unsafe { raise_pinned_preview(pinned_window(), false) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "with `Move to Top` off an update is a file swapped into the pin where it stands"
    );

    // SAFETY: both windows are this test's own; every global written here is restored below.
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
        let _ = DestroyWindow(in_front);
    }
    pin_real_window::stand_real_pin_window_for_a_test(None);
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    PIN_FRONT_OWED.store(previous_front, Ordering::SeqCst);
    pin_stands_in_its_own_window(false);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
        config.pin_update_move_to_top = move_to_top;
    }
    stand_pin(previous_pin);
}

/// `Win`+`D` / taskbar Show Desktop minimizes the pin's own window (it offers a minimize box); pin state
/// stays up (`pinned()`), and `show_pinned_window` restores the window.
///
/// WHY this is a regression test: the window procedure once answered every `WM_SYSCOMMAND` as a close, and
/// Show Desktop arrives as `SC_MINIMIZE`, so the gesture meant to clear the screen ended Pin Mode. `Win`+`D`
/// never reaches an app as a key and no message names the desktop, so this message is the only road the
/// gesture has to the pin.
///
/// CONTRACT (`src/ui/preview_window/window_proc.rs::window_proc`, `WM_SYSCOMMAND` arm):
/// `SC_CLOSE` (mask `0xFFF0`; low 4 bits are app flags) is the only close — the window button / button menu
/// row. `Alt+F4` never reaches a message: the `WM_KEYDOWN | WM_SYSKEYDOWN` arm swallows `WM_SYSKEYDOWN`.
/// `SC_MINIMIZE` of a film-host pin's chrome is the pair's button
/// (`pin_film_host::the_shell_put_the_chrome_down` is true, so `window_proc` queues `MinimizeTo(Taskbar)`);
/// otherwise it falls to `DefWindowProcW` and minimizes this window. `SC_MAXIMIZE`/`SC_RESTORE` queue `PinCommand::Maximize` (the
/// pin's own box toggle, `pin_geometry::toggle_pin_maximized`) only in the direction that changes state; the
/// rest reaches `DefWindowProcW`. The taskbar stand-in
/// (`src/ui/preview_window/pin_taskbar.rs::pin_taskbar_proc`) answers its own `SC_RESTORE`/`SC_MINIMIZE` via
/// `handle_taskbar_restore` (asks a collapsed pin back, or shows and raises an on-screen pin) rather than
/// minimizing the stand-in.
///
/// No film host stands with this pin (`pin_film_host::film_host().is_none()`), which keeps `SC_MINIMIZE` off
/// the chrome road and on `DefWindowProcW`. A film pin's chrome minimize is the collapse instead, wherever
/// the Shell lists that chrome (a real click has been traced on it too):
/// `src/ui/preview_window/tests/pin_film_host_window.rs::a_pin_whose_chrome_is_the_pairs_button_is_put_away_by_the_shells_minimize`.
#[test]
fn the_shells_show_desktop_minimizes_a_pin_that_is_a_window_of_its_own() {
    let _room = the_room_to_itself();

    let previous_own = pin_is_its_own_window();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_end = PIN_END_REQUESTED.swap(false, Ordering::SeqCst);
    let previous_topmost = pin_always_on_top();
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }

    // Off-screen box the pin state holds, and the app's real pin window (`real_pin_window_at`) made for it:
    // the class and procedure answering the Shell command here are the app's real pin window, not a
    // stand-in's.
    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    stand_pin(Some(overlay_pin(box_, PinChrome::always())));
    pin_stands_in_its_own_window(true);
    let pin_hwnd = unsafe {
        pin_real_window::stand_real_pin_window_for_a_test(None);
        pin_real_window::real_pin_window_at(box_)
    }
    .expect("the pin's own window");

    // No film host stands with this pin: no pair whose chrome could be read as the pair's button, so the
    // command reaches `DefWindowProcW` (see `pin_film_host::the_shell_put_the_chrome_down`).
    assert!(
        pin_film_host::film_host().is_none(),
        "the pin stood here is no pair of windows: it has no film host"
    );

    // What Show Desktop sends every window with a minimize box (`SC_MINIMIZE`, `LPARAM(0)`): as an ordinary
    // window, this one must reach `DefWindowProcW` and minimize.
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        );
    }

    assert!(
        !PIN_END_REQUESTED.load(Ordering::SeqCst),
        "Show Desktop minimizes a window rather than closing it, so the pin is not asked to end"
    );
    assert!(
        pinned(),
        "the pin stands with its window down with the rest of the desktop"
    );
    assert!(
        unsafe { IsIconic(pin_hwnd).as_bool() },
        "and it is the window that went down: the command reaches the default procedure, which is \
         where a window minimizes"
    );

    // `pin_film_host::the_button_follows_the_setting` writes `WS_EX_APPWINDOW` on the pin's own window (no
    // film host is up): the minimized pin keeps its taskbar button, so the Shell can find and restore it.
    unsafe { pin_film_host::the_button_follows_the_setting() };
    assert_ne!(
        unsafe { GetWindowLongPtrW(pin_hwnd, GWL_EXSTYLE) } & WS_EX_APPWINDOW.0 as isize,
        0,
        "the minimized Always On Top pin window keeps the app-window bit its taskbar button is read from"
    );

    // And the road that puts it back up: `show_pinned_window` (called directly here) treats the iconic window
    // as down (`the_pin_window_is_down` counts `IsIconic`), restores it with the show, and re-applies the
    // box after it (the restore lands at the box the window went down in, not the minimized rect).
    unsafe { show_pinned_window(pin_hwnd) };
    assert!(
        !unsafe { IsIconic(pin_hwnd).as_bool() },
        "the pin comes back up with the desktop it went down with"
    );
    assert_eq!(
        unsafe {
            let mut rect = RECT::default();
            let _ = GetWindowRect(pin_hwnd, &mut rect);
            (rect.left, rect.top, rect.right, rect.bottom)
        },
        box_,
        "and it comes back where it stood, which is not where a minimized window sits"
    );

    // Caption double-click also arrives as `WM_SYSCOMMAND` (`SC_MAXIMIZE`): a native maximize box is unknown
    // to pin state, so the pin's own maximize is queued instead (`window_proc` `WM_SYSCOMMAND` arm ->
    // `PinCommand::Maximize` -> `pin_geometry::toggle_pin_maximized`).
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MAXIMIZE as usize),
            LPARAM(0),
        );
    }
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Maximize),
        "the caption's maximize is the pin's own, so its box and its bound are the ones recorded"
    );

    // `SC_RESTORE` while the pin is not maximized falls through to `DefWindowProcW`: nothing is queued for a
    // toggle the pin has no box to come back from.
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }
    assert_eq!(
        take_pin_command(),
        None,
        "a restore of a pin that is not maximized asks the pin for nothing"
    );

    // Same command while the pin is maximized: the toggle back, queued as `PinCommand::Maximize`.
    with_pin(|pin| pin.restore = Some((0, 0, 400, 300)));
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_RESTORE as usize),
            LPARAM(0),
        );
    }
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Maximize),
        "the window's own restore of a maximized pin is the pin's restore"
    );
    with_pin(|pin| pin.restore = None);

    // `SC_CLOSE` is still a close (the button's menu row): ends the pin via `close_asked_of_the_window`.
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_CLOSE as usize),
            LPARAM(0),
        );
    }
    assert!(
        PIN_END_REQUESTED.load(Ordering::SeqCst),
        "the Shell's Close is the pin's end, and the pin is ended rather than its window destroyed"
    );
    assert!(
        unsafe { IsWindow(pin_hwnd).as_bool() },
        "the pin is ended rather than its window destroyed, because the window is this app's for the \
         life of the process"
    );

    // `WM_CLOSE` — the close `Alt+F4` would give were system keys not swallowed (`window_proc`
    // `WM_KEYDOWN | WM_SYSKEYDOWN` arm) — is the same end.
    PIN_END_REQUESTED.store(false, Ordering::SeqCst);
    unsafe {
        let _ = SendMessageW(pin_hwnd, WM_CLOSE, WPARAM(0), LPARAM(0));
    }
    assert!(
        PIN_END_REQUESTED.load(Ordering::SeqCst),
        "and a `WM_CLOSE`, which is the window's own close, is one too"
    );

    // SAFETY: the window is this test's own; every global written here is restored below.
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = previous_topmost;
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PIN_END_REQUESTED.store(previous_end, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// A Shell-minimized pin comes back at the box of the file it is now showing (the take-up's box), not the
/// box it went down in.
///
/// WHY: `MoveWindow`/`SetWindowPos` are refused while `IsIconic` stands, and the show that restores the
/// window lands at `WINDOWPLACEMENT`'s normal position (the box it went down in). A file picked while the pin
/// was away is a take-up at *that* file's box, so the window came back at the old file's box while the
/// document in its band was placed at the new one (the `WebView2` viewer is a window of its own and moved;
/// the chrome around it did not). `show_pinned_window` therefore re-applies the box after the show
/// (`if iconic && !IsZoomed`).
#[test]
fn a_pin_the_shell_minimized_comes_back_at_the_box_of_the_file_it_is_showing() {
    let _room = the_room_to_itself();

    let previous_own = pin_is_its_own_window();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();

    // The pin as the previous file left it, and the box the arriving file asks for — another kind/shape is
    // another take-up box, not the box it went down in.
    //
    // GOTCHA: the arriving box must be a real on-display rect: Windows keeps no normal position off every
    // display (a placement naming one is snapped into the work area, measured), a second reason the take-up's
    // box must be written after the show rather than left to it. The window stays away until the show under
    // test and is destroyed at the end.
    let stood = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    let arriving = (100, 100, 460, 400);
    stand_pin(Some(overlay_pin(stood, PinChrome::always())));
    pin_stands_in_its_own_window(true);
    let pin_hwnd = unsafe {
        pin_real_window::stand_real_pin_window_for_a_test(None);
        pin_real_window::real_pin_window_at(stood)
    }
    .expect("the pin's own window");

    // The pin put away as a window: the Shell's own minimize (`SC_MINIMIZE`).
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        );
    }
    assert!(
        unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the window is away, which is the state a move cannot reach"
    );

    // The file arriving while it is away: a take-up at its own box; `show_pinned_window` puts the new file on
    // the window.
    let arriving_pin = overlay_pin(arriving, PinChrome::always());
    let content = arriving_pin.content;
    let window = arriving_pin.window_box();
    unsafe {
        stand_pin(Some(arriving_pin));
        show_pinned_window(pin_hwnd);
    }

    let (left, top, right, bottom) = unsafe {
        let mut rect = RECT::default();
        let _ = GetWindowRect(pin_hwnd, &mut rect);
        (rect.left, rect.top, rect.right, rect.bottom)
    };

    assert!(
        !unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the new file puts the window back on the screen"
    );
    assert_eq!(
        (left, top, right, bottom),
        (window.0, window.1, window.2, window.3),
        "and the window it comes back as is the one the arriving file's box asked for, so the band\n         \
         the document stands in is the band a press on the chrome is answered against"
    );
    assert_eq!(
        content,
        (left, top, right, bottom),
        "the pin's media is the window's own box for a kind whose chrome is drawn over it"
    );

    // SAFETY: the window is this test's own; every global written here is restored below.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// Drop guard for `crate::app::detach::this_window_is_its_own`: the detached flag is process-wide for the
/// rest of the process's life and the test process outlives many windows, so it is cleared on scope exit
/// (panics included) via `forget_this_window_is_its_own`.
struct AWindowOfItsOwnNoLonger;

impl Drop for AWindowOfItsOwnNoLonger {
    fn drop(&mut self) {
        crate::app::detach::forget_this_window_is_its_own();
    }
}

/// A window of its own answers its own close: the taskbar button's Close row and the group's Close all
/// windows end the pin the way the caption's cross does — `PinCommand::Close` — instead of the tray's ask
/// (`PIN_END_REQUESTED`), which a detached window spends without acting on it
/// (`window_proc::close_asked_of_the_window`).
#[test]
fn a_window_of_its_own_ends_the_pin_when_the_shell_closes_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_end = PIN_END_REQUESTED.swap(false, Ordering::SeqCst);

    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    stand_pin(Some(overlay_pin(box_, PinChrome::always())));
    let pin_hwnd = unsafe {
        pin_real_window::stand_real_pin_window_for_a_test(None);
        pin_real_window::real_pin_window_at(box_)
    }
    .expect("the pin's own window");

    // The flip: this process is the window (detached), not a pin of the tray's; a detached loop spends the
    // tray's `PIN_END_REQUESTED` ask without acting on it.
    crate::app::detach::this_window_is_its_own();
    let _flipped = AWindowOfItsOwnNoLonger;
    while take_pin_command().is_some() {}

    // The button's own Close row (`WM_CLOSE`) and the `SC_CLOSE` the Shell's group command arrives as.
    for (msg, wparam, named) in [
        (WM_CLOSE, WPARAM(0), "the button's Close"),
        (WM_SYSCOMMAND, WPARAM(SC_CLOSE as usize), "`SC_CLOSE`"),
    ] {
        unsafe {
            let _ = SendMessageW(pin_hwnd, msg, wparam, LPARAM(0));
        }

        assert!(
            !PIN_END_REQUESTED.load(Ordering::SeqCst),
            "{named} is not the tray's ask: a window of its own spends that without acting on it"
        );
        assert_eq!(
            take_pin_command(),
            Some(PinCommand::Close),
            "and it is the pin's own close, the road its caption's cross takes"
        );
    }

    assert!(
        unsafe { IsWindow(pin_hwnd).as_bool() },
        "the window is left standing for the take-down that ends it, and the process with it"
    );

    // SAFETY: the window is this test's own; every global written here is restored below.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
    }
    PIN_END_REQUESTED.store(previous_end, Ordering::SeqCst);
    stand_pin(previous_pin);
}

/// Own-window pin takes the topmost band for the moment it appears and gives it straight back, only when
/// `Always On Top` is off and the window is off screen (`showing_takes_the_band_to_appear`).
///
/// Requirement: the pin is exactly on top of everything at the moment it appears; with `Always On Top` off it
/// is then an ordinary window the next click can put behind.
#[test]
fn a_pin_that_is_a_window_of_its_own_takes_the_band_to_appear_and_gives_it_back() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let before = pin_always_on_top();

    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    pin_stands_in_its_own_window(true);
    assert!(
        showing_takes_the_band_to_appear(false),
        "a pin that is a window of its own, off the screen and not Always On Top appears over          everything: `HWND_TOP` is refused for a process that does not hold the foreground"
    );
    assert!(
        !showing_takes_the_band_to_appear(true),
        "a pin already on the screen is left where the user's own clicks put it: a repaint is not an          appearance, and a band on every repaint is a pin that could not be put behind anything"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = true;
    }
    assert!(
        !showing_takes_the_band_to_appear(false),
        "a pin that is Always On Top is going to the band above everything anyway, so it is not          taken and given back first"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }
    pin_stands_in_its_own_window(false);
    assert!(
        !showing_takes_the_band_to_appear(false),
        "the kinds still standing in the preview's window keep the plain raise they have always had"
    );

    pin_stands_in_its_own_window(false);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// The bubble a right-click `To Bubble` row leaves stands centred on the point the hand pressed, not on the
/// minimize button box a button collapse targets (see `pin_bubble::collapse_pin_to_at`).
#[test]
fn a_bubble_asked_for_at_a_point_stands_centred_on_it() {
    let _room = the_room_to_itself();

    let previous_pin = take_pin_for_a_test();
    let previous_bubble = PIN_BUBBLE_HWND.load(Ordering::SeqCst);

    // SAFETY: test-owned window, created and destroyed under `the_room_to_itself` (one pin test at a time).
    let bubble = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            700,
            500,
            120,
            120,
            None,
            None,
            None,
            None,
        )
        .expect("a window for the bubble")
    };
    PIN_BUBBLE_HWND.store(bubble.0 as isize, Ordering::SeqCst);

    stand_pin(Some(overlay_pin((100, 100, 420, 340), PinChrome::always())));

    // The point named by the hand rather than the minimize button box.
    let point = (600, 400);
    collapse_pin_to_at(PinMinimizeTo::Bubble, Some(point));

    let mut rect = RECT::default();
    assert!(
        unsafe { GetWindowRect(bubble, &mut rect) }.is_ok(),
        "the bubble the collapse stands the pin in is a window of its own"
    );
    assert_eq!(
        ((rect.left + rect.right) / 2, (rect.top + rect.bottom) / 2),
        point,
        "the circle a `To Bubble` press leaves is centred on the place the row was pressed"
    );

    // SAFETY: the window is this test's own; the app's globals and pin state are restored below.
    unsafe {
        let _ = DestroyWindow(bubble);
    }
    PIN_BUBBLE_HWND.store(previous_bubble, Ordering::SeqCst);
    stand_pin(previous_pin);
}

/// A pin of `kind` showing `path` in a window of the suite's own (`a_window_of_the_suite`), with a second
/// suite window opened over it — the arrangement a press on the band meets once the pair has been put behind
/// something, with `Pin Mode → Always on Top` off.
///
/// The caller holds `the_room_to_itself` and restores every global written here (`PREVIEW_HWND`,
/// `CURRENT_MEDIA`, the real-pin-window handle, own-window flag, `pin_always_on_top`). Returns
/// `(in_front, pin_hwnd, box_)` — the overlying window, the pin's own window, and the pin's box.
unsafe fn a_put_behind_pin(kind: MediaType, path: &Path) -> (HWND, HWND, ScreenRegion) {
    let box_ = (100, 100, 420, 340);
    let pin_hwnd = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        )
    };
    let in_front = unsafe {
        a_window_of_the_suite(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        )
    };
    pin_real_window::stand_real_pin_window_for_a_test(Some(pin_hwnd));

    let mut media = create_loading_media(8, 8);
    media.media_type = kind;
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(media);
    }
    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.path = path.to_path_buf();
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = false;
    }

    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "the window made after the pin is the window the pair is behind"
    );
    (in_front, pin_hwnd, box_)
}

/// Press on the band of a pin whose engine page *runs*: the band is taken for the pair and the page is placed
/// last. The page is a top-level window in front of the pin, so the click activates that window rather than
/// the pin; the raise is the one thing Windows does not refuse a background process
/// (`pin_lifecycle::put_pin_at_the_front`, `a_running_page_holds_the_band`).
#[test]
fn a_running_pages_press_takes_the_band_and_puts_the_page_back_above_it() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();

    let (in_front, pin_hwnd, content) =
        unsafe { a_put_behind_pin(MediaType::EngineSvg, Path::new("a-page.html")) };
    // A page that runs is the one document the engine hands the pointer and keyboard: its ex-style drops
    // `WS_EX_NOACTIVATE` (`src/engines/webview_preview/environment.rs::ex_style_for`), so the click lands on
    // its window (in front of the pin), not on the pin.
    webview_preview::stand_the_shown_page_in(true);
    webview_preview::clear_placement_for_test();

    unsafe { put_pin_at_the_front(pin_hwnd) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(pin_hwnd, in_front) },
        "a press on a page raised the pin over the window the pair was behind"
    );
    let (path, area) = webview_preview::placed_for_test()
        .expect("the page is placed again after the pin is raised");
    assert_eq!(path, Path::new("a-page.html"));
    assert_eq!(
        (area.x, area.y, area.width, area.height),
        (
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1
        ),
        "the page is put in the band the raised pin frames"
    );

    unsafe {
        put_away_a_window_of_the_suite(in_front);
        put_away_a_window_of_the_suite(pin_hwnd);
    }
    webview_preview::stand_the_shown_page_in(false);
    pin_real_window::stand_real_pin_window_for_a_test(None);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// A drawing or a specimen takes no band (unlike a running page): its page is a source the pin draws
/// through the Shell's own thumbnail of it (`pin_page_thumbnail`) — bottom of the order, invisible and
/// click-through — so the press on the band lands on the pin itself and the click's raise is Windows' own
/// activation rather than a band taken for another window (`paint::a_pages_band_is_hit_testable`).
///
/// What is still owed is the placement: `place_pinned_siblings` moves the page with the band the raised pin
/// frames and re-points the thumbnail registration (`pin_page_thumbnail::the_page_was_placed`).
#[test]
fn a_drawing_pins_press_takes_no_band_and_still_places_the_page() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();

    let (in_front, pin_hwnd, content) =
        unsafe { a_put_behind_pin(MediaType::EngineSvg, Path::new("a-drawing.svg")) };
    webview_preview::clear_placement_for_test();

    unsafe { put_pin_at_the_front(pin_hwnd) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "a drawing pin is left where Windows put it, with no band taken for it"
    );
    let (path, area) = webview_preview::placed_for_test()
        .expect("the page is placed again after the pin is raised");
    assert_eq!(path, Path::new("a-drawing.svg"));
    assert_eq!(
        (area.x, area.y, area.width, area.height),
        (
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1
        ),
        "the page is put in the band the raised pin frames"
    );

    unsafe {
        put_away_a_window_of_the_suite(in_front);
        put_away_a_window_of_the_suite(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(None);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// The same press on a picture pin takes no band: it stands in its own window, which Windows activates from
/// the click, and a raise here would be a band the setting does not name (`put_pin_at_the_front`).
#[test]
fn a_picture_pins_press_takes_no_band_and_places_no_page() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();

    let (in_front, pin_hwnd, _) =
        unsafe { a_put_behind_pin(MediaType::StaticImage, Path::new("a-drawing.png")) };
    webview_preview::clear_placement_for_test();

    unsafe { put_pin_at_the_front(pin_hwnd) };
    unsafe { settle_z_order() };
    assert!(
        unsafe { stands_over(in_front, pin_hwnd) },
        "a picture pin is left where Windows put it, with no band taken for it"
    );
    assert!(
        webview_preview::placed_for_test().is_none(),
        "and nothing of the browser's is placed for a picture"
    );

    unsafe {
        put_away_a_window_of_the_suite(in_front);
        put_away_a_window_of_the_suite(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(None);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}

/// Alt+Tab, a taskbar button click and a chrome click all activate the pin, not the page (a window of its
/// own): the activation places the page again so the band is not left blank or covered
/// (`src/ui/preview_window/window_proc.rs::window_proc`, `WM_ACTIVATE` arm -> `place_pinned_siblings`).
#[test]
fn an_engine_pins_activation_places_the_page_again() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();
    let previous_own = pin_is_its_own_window();
    let before = pin_always_on_top();

    let (in_front, pin_hwnd, content) =
        unsafe { a_put_behind_pin(MediaType::EngineFont, Path::new("a-specimen.ttf")) };
    webview_preview::clear_placement_for_test();

    unsafe {
        window_proc(pin_hwnd, WM_ACTIVATE, WPARAM(WA_ACTIVE as usize), LPARAM(0));
    }
    let (path, area) = webview_preview::placed_for_test()
        .expect("an activated engine pin places its page back in the band");
    assert_eq!(path, Path::new("a-specimen.ttf"));
    assert_eq!(
        (area.x, area.y, area.width, area.height),
        (
            content.0,
            content.1,
            content.2 - content.0,
            content.3 - content.1
        ),
        "the page is put in the pin's content box, which is what shows it above the pin"
    );

    unsafe {
        put_away_a_window_of_the_suite(in_front);
        put_away_a_window_of_the_suite(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(None);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_always_on_top = before;
    }
    stand_pin(previous_pin);
}
