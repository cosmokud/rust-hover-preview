use super::*;
// Desktop query (not pin state): `WindowFromPoint` answers which window is under a screen point,
// the same read the Explorer hook makes (`src/shell/explorer_hook/hover_location.rs::PointerTick::of`).
use windows::Win32::UI::WindowsAndMessaging::{DestroyWindow, WindowFromPoint};

/// Guard for `CONFIG.pin_mode_audio_seek` / `pin_mode_audio_end_of_file` / `pin_mode_audio_shuffle`:
/// `put(seek, end_of_file, shuffle)` writes all three and `Drop` restores them (same pattern as
/// `SeekSettings` in `src/ui/preview_window/tests/pin_audio_seek.rs`), so neighbouring tests see the
/// machine's own values.
struct MenuSettings {
    seek: AudioSeek,
    end_of_file: PinEndOfFile,
    shuffle: bool,
}

impl MenuSettings {
    fn put(seek: AudioSeek, end_of_file: PinEndOfFile, shuffle: bool) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = MenuSettings {
            seek: config.pin_mode_audio_seek,
            end_of_file: config.pin_mode_audio_end_of_file,
            shuffle: config.pin_mode_audio_shuffle,
        };
        config.pin_mode_audio_seek = seek;
        config.pin_mode_audio_end_of_file = end_of_file;
        config.pin_mode_audio_shuffle = shuffle;

        was
    }
}

impl Drop for MenuSettings {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.pin_mode_audio_seek = self.seek;
            config.pin_mode_audio_end_of_file = self.end_of_file;
            config.pin_mode_audio_shuffle = self.shuffle;
        }
    }
}

/// Guard for the three `CONFIG` fields the persistent `Info Panel`'s menu page reads:
/// `hover_info_panel_persist_in_pin_mode`, `hover_chrome_bar`, `hover_info_mode`. `put(mode)` sets
/// `hover_info_panel_persist_in_pin_mode = true`, `hover_chrome_bar = HoverChromeBar::InfoPanel` and
/// `hover_info_mode = mode`; `Drop` restores all three.
struct InfoPanelPutBack {
    persist: bool,
    bar: crate::config::config::HoverChromeBar,
    mode: crate::config::config::HoverInfoMode,
}

impl InfoPanelPutBack {
    fn put(mode: crate::config::config::HoverInfoMode) -> Self {
        let mut config = CONFIG.lock().expect("the configuration");
        let was = Self {
            persist: config.hover_info_panel_persist_in_pin_mode,
            bar: config.hover_chrome_bar,
            mode: config.hover_info_mode,
        };
        config.hover_info_panel_persist_in_pin_mode = true;
        config.hover_chrome_bar = crate::config::config::HoverChromeBar::InfoPanel;
        config.hover_info_mode = mode;
        was
    }
}

impl Drop for InfoPanelPutBack {
    fn drop(&mut self) {
        if let Ok(mut config) = CONFIG.lock() {
            config.hover_info_panel_persist_in_pin_mode = self.persist;
            config.hover_chrome_bar = self.bar;
            config.hover_info_mode = self.mode;
        }
    }
}

/// Guard for `Preview Settings → Document → Pin Mode → Full Mode`: writes `CONFIG.pdf_full_mode`
/// (start mode for new pins) and the standing pin's own mode (`set_the_pins_document_full`, read by
/// `the_pinned_document_is_full`); a full document is handed to Chromium's viewer when
/// `src/engines/pdf_viewer.rs::chromium_draws` holds. `Drop` restores both.
struct FullModePutBack(bool, bool);

impl FullModePutBack {
    fn put(on: bool) -> Self {
        // Both layers, like `PdfFullMode::stood_at` in `src/ui/preview_window/tests.rs`: the setting
        // new pins read, and the standing pin's mode (`PIN_DOCUMENT_FULL`) returned by
        // `the_pinned_document_is_full`.
        let pin_was = the_pinned_document_is_full();
        set_the_pins_document_full(on);
        let mut config = CONFIG.lock().expect("the configuration");
        let was = config.pdf_full_mode;
        config.pdf_full_mode = on;
        Self(was, pin_was)
    }
}

impl Drop for FullModePutBack {
    fn drop(&mut self) {
        set_the_pins_document_full(self.1);
        if let Ok(mut config) = CONFIG.lock() {
            config.pdf_full_mode = self.0;
        }
    }
}

/// Test guard owning a private config folder + `config.ini` for its thread
/// (`src/config/config/settings_io.rs::ConfigFolderOfItsOwn`): serializes guarded tests on
/// `FILE_TURN`, clears `HELD_FOLDER` and deletes the folder on drop. Keeps menu-row saves out of
/// the real config file a running app's watcher reloads (`src/main.rs::watch_the_configuration`).
struct ConfigFilePutBack {
    _folder: crate::config::config::ConfigFolderOfItsOwn,
}

impl ConfigFilePutBack {
    fn take() -> Self {
        Self {
            _folder: crate::config::config::ConfigFolderOfItsOwn::take(),
        }
    }
}

/// Guard for the `CURRENT_MEDIA` slot (`src/ui/preview_window/media_data.rs::CURRENT_MEDIA`):
/// `put(kind)` takes the old media and stores a 1x1 `static_image_media` of `kind`; `Drop` restores.
/// Menu row sets read the kind from the slot via `current_media_type()` (`pinned_menu_paint`,
/// `a_sound_is_playing`), not from the pin, so a menu test must stand its kind here.
struct MediaKindPutBack {
    was: Option<MediaData>,
}

impl MediaKindPutBack {
    fn put(kind: MediaType) -> Self {
        let was = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let media = static_image_media(Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)), kind);
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = Some(media);
        }

        Self { was }
    }
}

impl Drop for MediaKindPutBack {
    fn drop(&mut self) {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = self.was.take();
        }
    }
}

/// Guard for `TEXT_PREVIEW_HOLDING` (`src/app/seam.rs::TEXT_PREVIEW_HOLDING`), the process-wide
/// `Fact<AtomicBool>` written by `src/ui/preview_window/pointer.rs::publish_pointer_hold` /
/// `clear_pointer_hold`: tells a pinned text/archive page's `Text` menu page from the window's
/// (`pin_right_click_page`). Text right-click menus are pinned-only: production publishes the flag
/// only from a pinned page's `text_state` (hover text previews are look-only and open no menu).
/// `put(holding)` swaps it; `Drop` stores the old value.
struct TextHoldingPutBack(bool);

impl TextHoldingPutBack {
    fn put(holding: bool) -> Self {
        Self(TEXT_PREVIEW_HOLDING.swap(holding, Ordering::AcqRel))
    }
}

impl Drop for TextHoldingPutBack {
    fn drop(&mut self) {
        TEXT_PREVIEW_HOLDING.store(self.0, Ordering::Release);
    }
}

/// Guard for a test's standing pin: holds the pin `take_pin_for_a_test` removed and calls
/// `stand_pin` with it on drop (panic-safe), so a test never leaves a pin up for the next one
/// (`src/ui/preview_window/pin_window.rs::stand_pin`).
struct PutBack(Option<PinnedPreview>);
impl Drop for PutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// Guard for `crate::app::detach::this_window_is_its_own()`: drop calls
/// `forget_this_window_is_its_own()` (test-only reset of the detached flag, remembered
/// always-on-top and volume latches), even on panic.
struct DetachedForTheTest;

impl Drop for DetachedForTheTest {
    fn drop(&mut self) {
        crate::app::detach::forget_this_window_is_its_own();
    }
}

/// Guard for the process-wide bubble slots: `put(hwnd)` writes `PIN_BUBBLE_HWND`
/// (`src/app/seam.rs::PIN_BUBBLE_HWND`); `Drop` stores 0 and clears
/// `src/ui/preview_window/pin_bubble.rs::BUBBLE_MENU`, so no later test inherits either.
struct BubblePutBack;

impl BubblePutBack {
    fn put(hwnd: HWND) -> Self {
        PIN_BUBBLE_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
        Self
    }
}

impl Drop for BubblePutBack {
    fn drop(&mut self) {
        PIN_BUBBLE_HWND.store(0, Ordering::SeqCst);
        if let Ok(mut menu) = BUBBLE_MENU.lock() {
            *menu = None;
        }
    }
}

/// `PinnedPreview::for_test()` with content box `(100,100)-(500,420)` and the default
/// `PinFrame::Shaped`/`overlay: true` pin fields, so `pin_shows_an_audio_card` is false: it uses
/// the bubble-shared window menu rather than the sound card's `PIN_MENU_ROWS`.
fn a_picture_whose_menu_fits_the_screen() -> PinnedPreview {
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 500, 420);
    pin
}

/// `sound_pin()` with content box `(100,100)-(500,420)`: big enough to leave the menu its room.
/// Panel placement uses the display work area of the click point, not the card box
/// (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint` via
/// `pin_chrome::menu_popup_from_point`), so the menu may be taller than the card.
fn a_sound_card_whose_menu_fits_the_screen() -> PinnedPreview {
    PinnedPreview {
        content: (100, 100, 500, 420),
        ..sound_pin()
    }
}

/// Sound card menu rows and marks match `PIN_MENU_ROWS` (`src/ui/preview_window/pin_menu.rs`):
/// `Playlist` (Check) | rule | `Detach Window` (disabled only when detached), `To Bubble`,
/// `To Taskbar`, `Close` | rule | hold row (`Play`/`Pause`), `Next File`, `Previous File` | rule |
/// `Shuffle` (Check), `End of File`, `Hover Seek`, `Pin Mode Seek` (Door) | rule |
/// `Open in Default App`, `Open With...`, `Open Path`, `Details...`.
/// Flyouts: `END_OF_FILE_CHOICES` `["Pause", "Loop", "Jump"]`, `SEEK_CHOICES` `["Remember",
/// "From the Start", "From the Middle", "Random"]`; `Bullet` on the in-force `CONFIG` value.
#[test]
fn the_menu_holds_the_settings_it_is_the_face_of() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Middle, PinEndOfFile::Continue, true);

    let top = menu_rows(false);
    let labels: Vec<&str> = top.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Playlist",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
            "",
            "Play",
            "Next File",
            "Previous File",
            "",
            "Shuffle",
            "End of File",
            "Hover Seek",
            "Pin Mode Seek",
            "",
            "Open in Default App",
            "Open With...",
            "Open Path",
            "Details...",
        ]
    );
    assert!(
        matches!(top[1].mark, pin_chrome::MenuMark::Separator),
        "the band's own row stands above a rule, so that it reads as a thing of the window\
         rather than as one of the ways out of it"
    );
    assert!(
        matches!(top[6].mark, pin_chrome::MenuMark::Separator),
        "the rule between the ways out of the pin and the playback is a rule, not a row"
    );
    assert!(
        matches!(
            top[row_at(&top, "End of File")].mark,
            pin_chrome::MenuMark::Door
        ),
        "the end-of-file row opens the choices, so it is a door rather than an answer"
    );
    assert!(
        matches!(
            top[row_at(&top, "Shuffle")].mark,
            pin_chrome::MenuMark::Check(true)
        ),
        "and the row between the doors is the check the shuffle is the face of"
    );
    assert!(
        matches!(
            top[row_at(&top, "Hover Seek")].mark,
            pin_chrome::MenuMark::Door
        ),
        "and so is the hover seek row"
    );
    assert!(
        matches!(
            top[row_at(&top, "Pin Mode Seek")].mark,
            pin_chrome::MenuMark::Door
        ),
        "and so is the pin mode seek row"
    );

    let ends = end_of_file_rows();
    let labels: Vec<&str> = ends.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(labels, ["Pause", "Loop", "Jump"]);
    let marked = ends
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked,
        Some(2),
        "the pin steps on at the end of a file, so that choice is the one marked"
    );

    let choices = pin_mode_seek_rows();
    let labels: Vec<&str> = choices.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        ["Remember", "From the Start", "From the Middle", "Random"]
    );
    let marked = choices
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked,
        Some(2),
        "the pin plays from the middle, so that choice is the one marked"
    );

    // Defaults (`DEFAULT_PIN_MODE_AUDIO_SEEK` = Start, `DEFAULT_PIN_MODE_AUDIO_END_OF_FILE` =
    // Loop, `DEFAULT_PIN_MODE_AUDIO_SHUFFLE` = false) mark From the Start, Loop and Shuffle
    // unchecked.
    let _settings = MenuSettings::put(
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        DEFAULT_PIN_MODE_AUDIO_SHUFFLE,
    );
    let top = menu_rows(false);
    assert!(
        matches!(
            top[row_at(&top, "Shuffle")].mark,
            pin_chrome::MenuMark::Check(false)
        ),
        "the shuffle starts off, so its row is unchecked"
    );
    let ends = end_of_file_rows();
    let marked = ends
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked,
        Some(1),
        "a pinned sound loops, so that choice is the one marked"
    );
    let choices = pin_mode_seek_rows();
    let marked = choices
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked,
        Some(1),
        "a pinned sound starts at the beginning, so that choice is the one marked"
    );
}

/// Sound card hold row (`PinMenuRow::Pause`) is labelled for the action: `Pause` while
/// `a_sound_is_playing()`, else `Play` (same convention as `bubble_menu_row_label`); the row index
/// in `PIN_MENU_ROWS`/`menu_rows` is fixed whatever the label says.
///
/// `a_sound_is_playing()` reads `CURRENT_MEDIA.video_process` or the engine route
/// (`video_player::is_playing() && !is_paused()`); the test takes/restores the `CURRENT_MEDIA` slot
/// and stands a `PlayerProcess::Noted(4)` in for a running player (test runs spawn none).
#[test]
fn the_hold_row_is_named_for_what_it_will_do() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // No media in the slot: hold row labelled `Play`.
    let rows = menu_rows(false);
    assert_eq!(
        rows[row_at(&rows, "Play")].label,
        "Play",
        "with nothing playing the hold row is a play"
    );
    assert!(
        rows.iter().all(|row| row.label != "Pause"),
        "and no row of it is a pause"
    );

    // `video_process = Some(PlayerProcess::Noted(4))`: label flips to `Pause` at the same index.
    let mut media = static_image_media(
        Arc::new(ImageFrame::new(vec![0u8; 4], 1, 1, 0)),
        MediaType::Audio,
    );
    media.video_process = Some(PlayerProcess::Noted(4));
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(media);
    }
    let rows = menu_rows(false);
    assert_eq!(
        rows[row_at(&rows, "Pause")].label,
        "Pause",
        "with a player running the hold row is a pause"
    );

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = previous_media;
    }
}

/// Right-click on a sound card opens its menu at the click point immediately: `open_pin_menu` sets
/// `pin.menu.open`/`point` (no animation), so `pinned_menu_geometry` is `None` before the press
/// and `Some` with `popup.panel.left/top == (x, y)` right after. A second open while up moves the
/// panel to the new point instead of closing it. Placement clamps into `work_area_at(point)`
/// (`pin_chrome::menu_popup_from_point`), not the card box.
#[test]
fn a_right_click_opens_the_menu_at_the_point_on_an_audio_pin() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    assert!(
        pinned_menu_geometry().is_none(),
        "a menu that has not been asked for is not painted"
    );

    let hwnd = HWND(0x1000 as *mut _);

    // Point with room: panel top-left == the click point (no clamp).
    let (x, y) = on_screen((20, 20));
    unsafe { open_pin_menu(hwnd, x, y, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    assert_eq!(
        (paint.popup.panel.left, paint.popup.panel.top),
        (x, y),
        "the panel's top-left is the point the right-click landed"
    );

    // Chrome page rows: `PIN_MENU_ROWS` order (Playlist | rule | exits | rule | hold/walk | rule |
    // Shuffle + three doors | rule | file rows).
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Playlist",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
            "",
            "Play",
            "Next File",
            "Previous File",
            "",
            "Shuffle",
            "End of File",
            "Hover Seek",
            "Pin Mode Seek",
            "",
            "Open in Default App",
            "Open With...",
            "Open Path",
            "Details...",
        ]
    );
    assert!(
        matches!(
            paint.rows[row_at(&paint.rows, "End of File")].mark,
            pin_chrome::MenuMark::Door
        ),
        "the end-of-file row opens the choices, so it is a door rather than an answer"
    );
    assert!(
        matches!(
            paint.rows[row_at(&paint.rows, "Shuffle")].mark,
            pin_chrome::MenuMark::Check(_)
        ),
        "and the row between the doors is the check the shuffle is the face of"
    );
    assert!(
        matches!(
            paint.rows[row_at(&paint.rows, "Hover Seek")].mark,
            pin_chrome::MenuMark::Door
        ),
        "and so is the hover seek row"
    );
    assert!(
        matches!(
            paint.rows[row_at(&paint.rows, "Pin Mode Seek")].mark,
            pin_chrome::MenuMark::Door
        ),
        "and so is the pin mode seek row"
    );
    assert!(
        paint.flyout.is_none(),
        "the main page is the menu's own rows"
    );

    // Second open at a new point moves the panel; the menu stays up.
    let (x, y) = on_screen((30, 40));
    unsafe { open_pin_menu(hwnd, x, y, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up");
    };
    assert_eq!(
        (paint.popup.panel.left, paint.popup.panel.top),
        (x, y),
        "a second right-click moves the panel to the new point"
    );

    // Corner click: placement clamps the panel into `work_area_at(point)` (not the card box), so a
    // menu taller than the card keeps every row on screen
    // (`src/ui/preview_window/pin_menu_window.rs::render_pin_menu`).
    let screen = work_area_at(x, y);
    unsafe {
        open_pin_menu(
            hwnd,
            screen.right - 2,
            screen.bottom - 2,
            PinMenuPage::Chrome,
        )
    };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up");
    };
    assert!(
        paint.popup.panel.right <= screen.right && paint.popup.panel.bottom <= screen.bottom,
        "a panel asked for near the corner of the screen is held inside it"
    );
    assert!(
        paint.popup.panel.left >= screen.left && paint.popup.panel.top >= screen.top,
        "and it is held inside the work area's own top-left"
    );
}

/// Right-click (`PinMenuPage::Chrome`) on a non-sound pin opens the window menu built from
/// `bubble_menu_rows(kind, standing=true, settings=true)` (`src/ui/preview_window/pin_bubble.rs`):
/// walk, rule, `Maximize`, rule, `Minimize to Bubble`/`Minimize to Taskbar` picks, rule,
/// `Detach Window`, `To Bubble`, `To Taskbar`, `Close`. `flyout` is `None`: only a sound card
/// builds one (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint`).
#[test]
fn a_right_click_on_a_pin_that_is_not_a_sound_opens_the_window_menu() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    // A `for_test()` picture pin (frame `Shaped`, overlay true) fails `pin_shows_an_audio_card`:
    // that predicate reads four pin fields (`collapsed`, `transport_bar`, `overlay`, `frame`), not
    // the media kind (`src/ui/preview_window/pin_lifecycle.rs::pin_shows_an_audio_card`).
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a pin that is not a sound opens the window's own menu")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "the window's menu is the menu a bubble holds, opened on the walk and the caption's own"
    );
    assert!(
        paint.flyout.is_none(),
        "no row of it opens a panel beside it"
    );
}

/// Right-click on the caption's written line (`PinMenuPage::CaptionText`) prepends
/// `CAPTION_COPY_ROWS` (`Copy Path`, `Copy Filename`, `Copy Details`, rule) above the
/// `bubble_menu_rows` window rows; `CaptionText` keeps `settings` true.
#[test]
fn a_right_click_on_the_caption_text_holds_the_copy_rows_above_the_windows_rows() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut wide = a_picture_whose_menu_fits_the_screen();
    wide.content = (100, 100, 700, 420);
    stand_pin(Some(wide));
    let Some(layout) = pinned_caption_text_layout() else {
        panic!("a standing pin's caption is laid out");
    };
    let Some(title) = layout.title.as_ref() else {
        panic!("its name is drawn on the strip");
    };
    assert_eq!(
        pinned_caption_text_at(title.left + 1, 5),
        Some(pin_chrome::CaptionTextPart::Filename),
        "a point on the name is on the caption's written line"
    );

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::CaptionText) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the caption text's menu is up")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Copy Path",
            "Copy Filename",
            "Copy Details",
            "",
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "the three copy commands stand at the top of the caption text's menu, above a rule"
    );
    assert!(
        matches!(paint.rows[3].mark, pin_chrome::MenuMark::Separator),
        "the rule stands between the copy commands and the window's rows"
    );
    assert!(
        paint.rows[2].disabled,
        "a pin with no facts to say lists Copy Details faded"
    );
    assert!(
        paint.flyout.is_none(),
        "no row of it opens a panel beside it"
    );
}

/// `copy_details_text(hwnd, "")` returns `false` and leaves the clipboard untouched
/// (`src/ui/preview_window/pin_menu.rs::copy_details_text`); `copy_details_row_press` is the one
/// road the caption's `Copy Details` row and the Info Panel's row share.
#[test]
fn copy_details_with_nothing_to_say_answers_nothing() {
    assert!(!unsafe { copy_details_text(HWND(0x1000 as *mut _), "") });
}

/// Right-click on the persistent Info Panel opens `PinMenuPage::InfoPanel` through the same
/// `open_pin_menu`/`pinned_menu_paint` as the pin window's right-clicks: `INFO_PANEL_MENU_ROWS`
/// (`Copy Details`, rule) above the window rows; `Copy Details` is disabled when
/// `pin_info_panel::details_for(pin)` is empty.
#[test]
fn a_right_click_on_the_info_panel_holds_copy_details_above_the_pins_rows() {
    let _room = the_room_to_itself();
    let _config_file = crate::config::config::ConfigFolderOfItsOwn::take();
    let _config = InfoPanelPutBack::put(crate::config::config::HoverInfoMode::Standard);
    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut pin = a_picture_whose_menu_fits_the_screen();
    pin.info = capture_pin_info(
        Path::new("sample.png"),
        None,
        Some(MediaType::StaticImage),
        false,
    );
    stand_pin(Some(pin));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::InfoPanel) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the info panel's menu is up")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Copy Details",
            "",
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Minimize to Bubble",
            "Minimize to Taskbar",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "the panel's own command stands above its rule and the pin window's rows"
    );
    assert!(
        matches!(paint.rows[1].mark, pin_chrome::MenuMark::Separator),
        "the rule stands between the panel's row and the pin's"
    );
    assert!(
        !paint.rows[0].disabled,
        "the picture's facts are there for the panel to copy"
    );
    assert!(
        paint.flyout.is_none(),
        "no row of it opens a panel beside it"
    );
}

/// `caption_copy_path` mirrors Explorer's `Copy as path`: `src/paths.rs::plain_path` strips the
/// `\\?\` prefix (`\\?\UNC\` -> `\\`) and the result is wrapped in double quotes, so spaces stay
/// one name.
#[test]
fn copy_path_quotes_the_plain_path() {
    assert_eq!(
        caption_copy_path(Path::new(r"\\?\F:\Sample Folder\sample file.jpg")),
        r#""F:\Sample Folder\sample file.jpg""#
    );
    assert_eq!(
        caption_copy_path(Path::new(r"\\?\UNC\server\share\sample file.jpg")),
        r#""\\server\share\sample file.jpg""#
    );
    assert_eq!(
        caption_copy_path(Path::new(r"F:\Sample Folder\sample file.jpg")),
        r#""F:\Sample Folder\sample file.jpg""#
    );
}

/// A click on the caption's detail run (`CaptionTextPart::Detail`) opens `PinMenuPage::CaptionText`;
/// `Copy Details` stays enabled because `pin.info.detail_in(current_pin_info_mode())` is non-empty.
#[test]
fn a_right_click_on_the_caption_facts_is_the_detail_run_and_offers_copy_details() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rhp-pin-menu-caption-detail");
    let _ = std::fs::create_dir_all(&folder);
    let path = folder.join("sample.png");
    let mut png = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    png.extend_from_slice(&[0, 0, 0, 13]);
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&[0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]);
    png.resize(2048, 0);
    std::fs::write(&path, &png).expect("a written fixture");
    let info = capture_pin_info(&path, None, Some(MediaType::StaticImage), false);

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut wide = a_picture_whose_menu_fits_the_screen();
    wide.content = (100, 100, 900, 420);
    wide.path = path.clone();
    wide.info = info;
    stand_pin(Some(wide));

    let Some(layout) = pinned_caption_text_layout() else {
        panic!("a standing pin's caption is laid out");
    };
    let Some(detail) = layout.detail.as_ref() else {
        panic!("its facts fit beside the name at this width");
    };
    assert_eq!(
        pinned_caption_text_at(detail.left + 1, 5),
        Some(pin_chrome::CaptionTextPart::Detail),
        "a point on the facts is the caption's detail run"
    );

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::CaptionText) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the caption text's menu is up")
    };
    assert!(
        !paint.rows[2].disabled,
        "a caption with facts keeps Copy Details offered"
    );

    let _ = std::fs::remove_file(&path);
    let _ = std::fs::remove_dir(&folder);
}

/// Caption tooltip restores what the strip omitted
/// (`src/text/pin_chrome/caption.rs::caption_tooltip_text`): `CaptionTextPart::Filename` ->
/// `title · detail` (whichever exists), `Detail` -> detail alone. A caption narrowed past its name
/// draws no runs, yet its empty title room (`0..name_right`, `line_present`) still answers
/// `Filename`; the name tooltip exists only while `!detail_complete`
/// (`CaptionTextLayout::tooltip_part_at`).
#[test]
fn a_caption_text_tooltip_says_the_whole_line_where_the_strip_left_it_off() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rhp-pin-menu-caption-tooltip");
    let _ = std::fs::create_dir_all(&folder);
    let path = folder.join("sample.png");
    let mut png = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    png.extend_from_slice(&[0, 0, 0, 13]);
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&[0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]);
    png.resize(2048, 0);
    std::fs::write(&path, &png).expect("a written fixture");
    let info = capture_pin_info(&path, None, Some(MediaType::StaticImage), false);
    let detail = info.detail_in(crate::config::config::PinInfoMode::Standard);

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut narrow = a_picture_whose_menu_fits_the_screen();
    narrow.content = (100, 100, 400, 420);
    narrow.path = path.clone();
    narrow.info = info;
    stand_pin(Some(narrow));

    let Some(layout) = pinned_caption_text_layout() else {
        panic!("a standing pin's caption is laid out");
    };
    assert!(layout.title.is_none(), "no name fits the narrow strip");
    assert_eq!(
        layout.tooltip_part_at(1, 15),
        Some(pin_chrome::CaptionTextPart::Filename),
        "the empty title room still owes the caption's line"
    );

    let mut narrow = take_pin_for_a_test().expect("the narrow pin is still standing");
    narrow.tooltip.text_shown = Some(pin_chrome::CaptionTextPart::Filename);
    stand_pin(Some(narrow));
    let paint = pinned_paint().expect("a standing pin has a paint");
    let tooltip = paint
        .tooltip
        .expect("the caption's name tooltip was taken out for the paint");
    assert!(matches!(tooltip.anchor, PinTooltipAnchor::Filename));
    assert_eq!(
        tooltip.text,
        format!("sample.png · {detail}"),
        "the name's tooltip names the file and then says its facts"
    );

    let mut narrow = take_pin_for_a_test().expect("the narrow pin is still standing");
    narrow.tooltip.text_shown = Some(pin_chrome::CaptionTextPart::Detail);
    stand_pin(Some(narrow));
    let paint = pinned_paint().expect("a standing pin has a paint");
    let tooltip = paint
        .tooltip
        .expect("the caption's facts tooltip was taken out for the paint");
    assert!(matches!(tooltip.anchor, PinTooltipAnchor::Detail));
    assert_eq!(tooltip.text, detail, "the facts keep their own wording");

    let _ = std::fs::remove_file(&path);
    let _ = std::fs::remove_dir(&folder);
}

/// Right-click on a non-card pin's media opens `PinMenuPage::Body`:
/// `bubble_menu_rows(kind, standing=true, settings=false)` -> `Next File`, `Previous File`, rule,
/// `Maximize`, rule, `Detach Window`, `To Bubble`, `To Taskbar`, `Close`; no Check/Bullet marks.
#[test]
fn a_right_click_on_the_media_holds_no_setting_rows() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Body) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a right-click on the media opens the window's own menu")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "the media's menu acts on the file and writes no setting"
    );
    let marks_a_setting = paint.rows.iter().any(|row| {
        matches!(
            row.mark,
            pin_chrome::MenuMark::Check(_) | pin_chrome::MenuMark::Bullet
        )
    });
    assert!(!marks_a_setting, "nothing on it carries a setting's mark");
}

/// Standing window menu (`bubble_menu_rows(kind, standing=true, settings=false)`): walk, rule,
/// `Maximize`, `Toggle` under it when `bubble_space_toggles(kind)` (`Video`/`NativeVideo`/`Audio`),
/// rule, `Detach`, `To Bubble`, `To Taskbar`, `Close`. A bubble (`standing=false`) opens on `Toggle`
/// instead when the kind plays and has no `Maximize`/`To Bubble`. `maximized`
/// (`pin.restore.is_some()`) renames `Maximize` to `Restore`; the command is
/// `PinCommand::Maximize` either way.
#[test]
fn a_standing_menu_opens_on_the_walk_and_the_maximize_under_it() {
    let _room = the_room_to_itself();

    // Video pin: walk, Maximize, Toggle glued under it, then the exits.
    assert_eq!(
        bubble_menu_rows(Some(MediaType::Video), true, false),
        vec![
            BubbleMenuRow::NextFile,
            BubbleMenuRow::PreviousFile,
            BubbleMenuRow::Separator,
            BubbleMenuRow::Maximize,
            BubbleMenuRow::Toggle,
            BubbleMenuRow::Separator,
            BubbleMenuRow::Detach,
            BubbleMenuRow::ToBubble,
            BubbleMenuRow::ToTaskbar,
            BubbleMenuRow::Close,
        ],
        "a film's menu opens on the walk and the maximize, and the ways out are under their rule"
    );

    // StaticImage (no Toggle): Maximize alone under the walk's rule.
    assert_eq!(
        bubble_menu_rows(Some(MediaType::StaticImage), true, false),
        vec![
            BubbleMenuRow::NextFile,
            BubbleMenuRow::PreviousFile,
            BubbleMenuRow::Separator,
            BubbleMenuRow::Maximize,
            BubbleMenuRow::Separator,
            BubbleMenuRow::Detach,
            BubbleMenuRow::ToBubble,
            BubbleMenuRow::ToTaskbar,
            BubbleMenuRow::Close,
        ],
        "a picture's menu opens on the walk and the maximize"
    );

    // Maximized (`pin.restore = Some`): row labelled `Restore`, still `PinCommand::Maximize` (the
    // caption button's ask).
    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    with_pin(|pin| pin.restore = Some((0, 0, 400, 300)));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is up")
    };
    let restore = row_at(&paint.rows, "Restore");
    assert!(
        restore > row_at(&paint.rows, "Previous File"),
        "a maximized window's own row stands under the walk, named the way its caption's glyph is"
    );

    take_pin_command();
    let (x, y) = menu_row_point(&paint, restore);
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the maximize row is the menu's own"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Maximize),
        "and it asks for exactly what the caption's own maximize button asks"
    );
}

/// Standing document pin (`BubbleMenuRow::FullMode`, `src/ui/preview_window/pin_bubble.rs`) opens
/// on the document's mode: first row over a rule on every page (`Chrome` and `Body` alike),
/// labelled for the mode a press switches to (`Preview Mode` while `the_pinned_document_is_full()`,
/// else `Full Mode`). A press is a per-pin repin ask, not a setting: `switch_document_mode` ->
/// `ask_for_a_repin(path, !full)`; `CONFIG.pdf_full_mode`, its file, snapshot, generation and
/// `PREVIEW_SENDER` stay untouched.
#[test]
fn a_press_on_the_mode_row_turns_full_mode_over_from_the_chrome_and_the_frame() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _full = FullModePutBack::put(true);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    let path = pinned_path().expect("the pin is standing on a file");

    let full_mode = || {
        CONFIG
            .lock()
            .map(|config| config.pdf_full_mode)
            .unwrap_or(false)
    };

    // Config seeded at on in the test's own folder: a `commit_config` road (tray
    // `Preview Settings → Document → Pin Mode → Full Mode`) would rewrite the file, bump
    // `config_generation` and publish `ConfigChanged`; the test reads file bytes, `snapshot()`,
    // generation and `PREVIEW_SENDER` around every press/take-up and none may move.
    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let config_on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");
    let assert_setting_untouched = |place: &str| {
        assert!(
            full_mode(),
            "{place}: the setting itself is untouched: still on in the configuration"
        );
        assert!(
            crate::config::snapshot().pdf_full_mode,
            "{place}: and still on in the snapshot the tray menu is painted from"
        );
        assert_eq!(
            std::fs::read(&config_file).expect("the configuration file is there"),
            config_on_disk,
            "{place}: and the file on disk was never rewritten"
        );
    };

    // Chrome page: row 0 `Preview Mode` over a rule; the press asks for the page and leaves the
    // setting on.
    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a document pin's chrome menu is up")
    };
    assert_eq!(
        paint.rows[0].label, "Preview Mode",
        "a pin holding its document whole names the page a press switches to"
    );
    assert!(
        matches!(paint.rows[1].mark, pin_chrome::MenuMark::Separator),
        "and a rule stands under it, parting it from the walk"
    );
    let (x, y) = menu_row_point(&paint, 0);
    let (sender, published) = std::sync::mpsc::channel();
    let previous_sender = crate::app::seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .replace(sender);
    let generation_before = crate::app::seam::config_generation();
    let pressed = unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) };
    let generation_after = crate::app::seam::config_generation();
    *crate::app::seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|held| held.into_inner()) = previous_sender;
    assert!(pressed, "a hand on the mode row is the menu's own");
    assert!(
        !published
            .try_iter()
            .any(|message| matches!(message, crate::app::seam::PreviewMessage::ConfigChanged)),
        "and no ConfigChanged was published: the press is a per-pin ask, not a setting \\
         the tray's row would publish"
    );
    assert_eq!(
        generation_after, generation_before,
        "and the configuration generation did not move: `commit_config` \\
         (save, bump, publish) was never entered"
    );
    assert!(
        !pin_menu_is_open(),
        "and the menu goes away with the pick, so the pin is seen ending and coming back"
    );
    assert_setting_untouched("from the chrome");
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((path.clone(), false)),
        "and the pin was asked to be taken up again on its file through a hover, starting as the page, never converted where it stands"
    );

    // Take-up the repin ask makes, as the loop does it: `note_the_next_pins_document_mode` then
    // `begin_a_take_up` consumes `PIN_FULL_MODE_NEXT` into `PIN_DOCUMENT_FULL`
    // (`the_pinned_document_is_full`), config untouched. The pin now stands as the page for the
    // frame press below.
    let generation_before = crate::app::seam::config_generation();
    note_the_next_pins_document_mode(false);
    begin_a_take_up();
    assert_eq!(
        crate::app::seam::config_generation(),
        generation_before,
        "and the take-up bumped no generation either"
    );
    assert!(
        !the_pinned_document_is_full(),
        "and the take-up stands the pin as the page, for this pin alone"
    );
    assert_setting_untouched("from the chrome, taken up again");

    // Frame (`Body`) page: `FullMode` leads here too (it is about the document, not a setting row);
    // the pin is now the page, so the label is `Full Mode`, and no setting row (`Minimize to
    // Bubble`) is present.
    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Body) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a document pin's frame menu is up")
    };
    assert_eq!(
        paint.rows[0].label, "Full Mode",
        "a pin standing as the page names the viewer a press switches to, however the setting stands"
    );
    assert!(
        paint
            .rows
            .iter()
            .all(|row| row.label != "Minimize to Bubble"),
        "the frame menu still holds no other setting row"
    );
    let (x, y) = menu_row_point(&paint, 0);
    let (sender, published) = std::sync::mpsc::channel();
    let previous_sender = crate::app::seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|held| held.into_inner())
        .replace(sender);
    let generation_before = crate::app::seam::config_generation();
    let pressed = unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) };
    let generation_after = crate::app::seam::config_generation();
    *crate::app::seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|held| held.into_inner()) = previous_sender;
    assert!(pressed, "a hand on the mode row is the frame menu's own");
    assert!(
        !published
            .try_iter()
            .any(|message| matches!(message, crate::app::seam::PreviewMessage::ConfigChanged)),
        "and no ConfigChanged was published from the frame either"
    );
    assert_eq!(
        generation_after, generation_before,
        "and the configuration generation did not move from the frame either"
    );
    assert!(!pin_menu_is_open(), "and the menu goes away with the pick");
    assert_setting_untouched("from the frame");
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((path, true)),
        "and the pin was asked to be taken up again on its file through a hover, starting whole"
    );

    // Second take-up as the loop makes it: noted true + `begin_a_take_up` -> pin whole, with
    // config, file, snapshot and generation unchanged.
    let generation_before = crate::app::seam::config_generation();
    note_the_next_pins_document_mode(true);
    begin_a_take_up();
    assert_eq!(
        crate::app::seam::config_generation(),
        generation_before,
        "and the take-up back to whole bumped no generation either"
    );
    assert!(
        the_pinned_document_is_full(),
        "and the take-up stands the pin whole, for this pin alone"
    );
    assert_setting_untouched("from the frame, taken up again");
}

/// Same mode-row press with `CONFIG.pdf_full_mode` off: the `FullMode` row leads on `Chrome` and
/// `Body` for `Pdf`, `Office`, `Libre` and `Calibre` (`a_document_kind` in
/// `src/ui/preview_window/pin_bubble.rs`; extension matrix in `src/engines/pdf_viewer.rs` tests).
/// A press queues `ask_for_a_repin(path, true)`; `pdf_full_mode`, `crate::config::snapshot()`,
/// the config file bytes and `config_generation` stay untouched.
/// Take-up (`begin_a_take_up`): noted ask wins; else a standing pin keeps its `PIN_DOCUMENT_FULL`
/// (a swap's second take-up, see `install_pinned_media`); else `a_new_pins_document_is_full()`
/// (the setting) — so a take-up with no pin standing and no note starts as the page here.
#[test]
fn a_press_on_the_mode_row_turns_a_pin_whole_with_the_setting_off() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _full = FullModePutBack::put(false);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    let path = pinned_path().expect("the pin is standing on a file");

    // Config file seeded at off: read around every press/take-up below; bytes never change.
    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let config_on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");
    let assert_setting_off_untouched = |place: &str| {
        // Compute then drop the `CONFIG` guard before asserting (as `full_mode` above does): a
        // failed assert holding the lock would poison it for later tests.
        let setting_off = !CONFIG
            .lock()
            .map(|config| config.pdf_full_mode)
            .unwrap_or(true);
        assert!(
            setting_off,
            "{place}: the setting itself is untouched: still off in the configuration"
        );
        assert!(
            !crate::config::snapshot().pdf_full_mode,
            "{place}: and still off in the snapshot the tray menu is painted from"
        );
        assert_eq!(
            std::fs::read(&config_file).expect("the configuration file is there"),
            config_on_disk,
            "{place}: and the file on disk was never rewritten"
        );
    };

    // Press the mode row on `page`: menu-owned, no `ConfigChanged`, generation unchanged, menu
    // closed.
    let press_the_mode_row = |page: PinMenuPage| {
        unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, page) };
        let Some(paint) = pinned_menu_geometry() else {
            panic!("a document pin's menu is up")
        };
        assert_eq!(
            paint.rows[0].label, "Full Mode",
            "a pin standing as the page names the viewer a press switches to, however the \n             setting stands"
        );
        let (x, y) = menu_row_point(&paint, 0);
        let (sender, published) = std::sync::mpsc::channel();
        let previous_sender = crate::app::seam::PREVIEW_SENDER
            .lock()
            .unwrap_or_else(|held| held.into_inner())
            .replace(sender);
        let generation_before = crate::app::seam::config_generation();
        let pressed = unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) };
        let generation_after = crate::app::seam::config_generation();
        *crate::app::seam::PREVIEW_SENDER
            .lock()
            .unwrap_or_else(|held| held.into_inner()) = previous_sender;
        assert!(pressed, "a hand on the mode row is the menu's own");
        assert!(
            !published
                .try_iter()
                .any(|message| matches!(message, crate::app::seam::PreviewMessage::ConfigChanged)),
            "and no ConfigChanged was published: the press is a per-pin ask, not a setting"
        );
        assert_eq!(
            generation_after, generation_before,
            "and the configuration generation did not move"
        );
        assert!(!pin_menu_is_open(), "and the menu goes away with the pick");
    };

    for page in [PinMenuPage::Chrome, PinMenuPage::Body] {
        press_the_mode_row(page);
        assert_eq!(
            crate::app::seam::take_the_repin_ask(),
            Some((path.clone(), true)),
            "and the pin was asked to be taken up again on its file through a hover, starting whole"
        );
        assert_setting_off_untouched("at the setting off");
    }

    // Other kinds carrying the row, from `Body`: Office, Libre (LibreOffice engine) and Calibre
    // (book); each asks repin true and leaves setting, snapshot and file untouched.
    for kind in [MediaType::Office, MediaType::Libre, MediaType::Calibre] {
        let _kind = MediaKindPutBack::put(kind);
        press_the_mode_row(PinMenuPage::Body);
        assert_eq!(
            crate::app::seam::take_the_repin_ask(),
            Some((path.clone(), true)),
            "{kind:?}: and the pin was asked to be taken up again starting whole"
        );
        assert_setting_off_untouched("at the setting off");
    }

    // Take-up: noted true + `begin_a_take_up` -> pin whole, config untouched. A second take-up with
    // no note over the still-standing pin keeps the pin's mode (a swap's second take-up,
    // `begin_a_take_up`); after `stand_pin(None)`, no note -> the setting's mode (page).
    let generation_before = crate::app::seam::config_generation();
    note_the_next_pins_document_mode(true);
    begin_a_take_up();
    assert_eq!(
        crate::app::seam::config_generation(),
        generation_before,
        "and the take-up bumped no generation either"
    );
    assert!(
        the_pinned_document_is_full(),
        "and the take-up stands the pin whole, for this pin alone"
    );
    assert_setting_off_untouched("taken up whole at the setting off");

    begin_a_take_up();
    assert!(
        the_pinned_document_is_full(),
        "and a second take-up over the standing pin, no repin asked for one, keeps the pin \
         whole at the setting off"
    );
    assert_setting_off_untouched("taken up again over the standing pin at the setting off");

    stand_pin(None);
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and a take-up with no pin standing and no repin asking starts as the page at the \
         setting off"
    );
    assert_setting_off_untouched("taken up plain at the setting off");
}

/// Detached window (`crate::app::detach::this_window_is_its_own()`): its own `Chrome` menu carries
/// the same live `FullMode` row (`Preview Mode`, enabled; `Detach Window` disabled). A press queues
/// `ask_for_a_repin(path, false)` for this process; `pdf_full_mode`, the config file bytes and
/// `is_detached()` stay as they stand — no other window is asked to change.
#[test]
fn a_press_on_the_mode_row_turns_full_mode_over_in_a_detached_window() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _full = FullModePutBack::put(true);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    crate::app::detach::this_window_is_its_own();
    let _detached = DetachedForTheTest;
    let _ = crate::app::seam::take_the_repin_ask();

    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    let path = pinned_path().expect("the detached pin is standing on a file");
    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let config_on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Chrome) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a detached document pin's chrome menu is up")
    };
    assert_eq!(
        paint.rows[0].label, "Preview Mode",
        "a detached pin holding its document whole names the page a press switches to"
    );
    assert!(
        !paint.rows[0].disabled,
        "and its mode row is live: the window's own process is what takes the pin up again"
    );
    let detach_row = row_at(&paint.rows, "Detach Window");
    assert!(
        paint.rows[detach_row].disabled,
        "while the hand-off row beside it stays spent"
    );

    let (x, y) = menu_row_point(&paint, 0);
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the mode row is the menu's own"
    );
    assert!(!pin_menu_is_open(), "and the menu goes away with the pick");
    assert_eq!(
        crate::app::seam::take_the_repin_ask(),
        Some((path, false)),
        "and the detached pin was asked to take its own file up again as the page"
    );
    assert!(
        CONFIG
            .lock()
            .map(|config| config.pdf_full_mode)
            .unwrap_or(false),
        "the Full Mode setting is left standing: only this window's pin changes mode"
    );
    assert_eq!(
        std::fs::read(&config_file).expect("the configuration file is there"),
        config_on_disk,
        "and the configuration file was never rewritten"
    );
    assert!(
        crate::app::detach::is_detached(),
        "and the window is still a window of its own"
    );
}

/// Swap's second take-up keeps the standing pin's document mode:
/// `src/ui/preview_window/pin_install.rs::install_pinned_media` queues a second
/// `PreviewMessage::Pin` for the installed file with `PIN_FULL_MODE_NEXT` empty (the repin
/// ask was consumed by the first take-up). `begin_a_take_up` order: noted ask, else a standing
/// pin's `the_pinned_document_is_full()`, else `a_new_pins_document_is_full()` (the setting).
/// WHY: a pin forced whole at setting off would come back as the page under its 1x1
/// `a_documents_media` placeholder and one forced to the page at setting on would come back whole
/// under its raster. With no pin standing, a take-up with nothing noted starts in the setting's mode.
#[test]
fn a_swaps_second_take_up_keeps_the_pins_own_mode_however_the_setting_stands() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _full = FullModePutBack::put(false);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    clear_the_next_pins_document_mode();
    assert!(
        pinned(),
        "the pin this test stands its second take-ups over is up"
    );

    // The setting alone, moved without the pin's fact: `FullModePutBack::put` stands both, and
    // this test is about the setting standing apart from `PIN_DOCUMENT_FULL`.
    let set_setting = |on: bool| {
        if let Ok(mut config) = CONFIG.lock() {
            config.pdf_full_mode = on;
        }
    };
    let setting_is_on = || {
        CONFIG
            .lock()
            .map(|config| config.pdf_full_mode)
            .unwrap_or(false)
    };

    // Setting off: forced-whole take-up, then the swap's second take-up over the standing pin
    // with no note -> keeps the pin whole.
    note_the_next_pins_document_mode(true);
    begin_a_take_up();
    assert!(
        the_pinned_document_is_full(),
        "and the take-up the ask noted stands the pin whole at the setting off"
    );
    assert!(!setting_is_on(), "with the setting itself still off");
    begin_a_take_up();
    assert!(
        the_pinned_document_is_full(),
        "and the swap's second take-up over the standing pin keeps it whole, however the \
         setting stands"
    );

    // Pin whose own mode is the page (its menu switched it back): keeps the page across a take-up
    // over the standing pin with no note.
    set_the_pins_document_full(false);
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and a standing pin whose own mode is the page keeps the page on its next take-up"
    );

    // Symmetrically at setting on: forced-page take-up, then the swap's second take-up over the
    // standing pin with no note -> keeps the pin as the page.
    set_setting(true);
    note_the_next_pins_document_mode(false);
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and the take-up the ask noted stands the pin as the page at the setting on"
    );
    assert!(setting_is_on(), "with the setting itself still on");
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and the swap's second take-up over the standing pin keeps it as the page, however \
         the setting stands"
    );

    // No pin standing: no pin mode to keep; a take-up with no note starts in the setting's mode at
    // either standing of the setting (the page fact left by the pin above is not carried over).
    stand_pin(None);
    assert!(!pinned(), "and now no pin stands");
    begin_a_take_up();
    assert!(
        the_pinned_document_is_full(),
        "and with no pin standing, a take-up with nothing noted starts whole at the setting on"
    );
    set_setting(false);
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and with no pin standing, a take-up with nothing noted starts as the page at the \
         setting off"
    );
}

/// `pin_right_click_page(y)` (window client px) picks the menu page a pinned window's right-click
/// asks for (text right-click menus are pinned-only: a hover text preview holds no `text_state`
/// and opens none): sound card -> `Chrome` on every row; film transport bar
/// (`bar.wanted && y >= bar.top`) -> `None`; `y < pin.caption` -> `Chrome`;
/// `TEXT_PREVIEW_HOLDING` (pinned text/archive/Peazip page) -> `Text`; else `Body`.
/// `Chrome`/`CaptionText`/`InfoPanel` keep settings rows; `Body`/`Text` do not.
#[test]
fn a_right_click_asks_for_the_page_its_row_of_the_window_holds() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _no_page = TextHoldingPutBack::put(false);

    // Sound card: `pin_shows_an_audio_card` -> `Chrome` on every row (no caption or bar).
    stand_pin(Some(sound_pin()));
    assert_eq!(
        pin_right_click_page(0),
        Some(PinMenuPage::Chrome),
        "the first row of a sound's card is the menu's"
    );
    assert_eq!(
        pin_right_click_page(200),
        Some(PinMenuPage::Chrome),
        "and so is a row well down it"
    );

    // Picture: title bar (`y < caption`) -> `Chrome` (with settings); media below -> `Body`.
    let picture = PinnedPreview::for_test();
    let caption = picture.caption;
    stand_pin(Some(picture));
    assert_eq!(
        pin_right_click_page(0),
        Some(PinMenuPage::Chrome),
        "the title bar of a picture is the menu's, settings and all"
    );
    assert_eq!(
        pin_right_click_page(caption + 1),
        Some(PinMenuPage::Body),
        "and the picture under it asks for the rows without the settings"
    );

    // Film: transport bar rows -> `None` (the player's); row above it -> `Body`.
    let mut film = PinnedPreview::for_test();
    film.transport_bar = true;
    film.transport_live = true;
    stand_pin(Some(film));
    let bar = pinned_transport_geometry().expect("a film's window carries a transport bar");
    assert_eq!(
        pin_right_click_page(bar.top),
        None,
        "the bar's own first row is the player's"
    );
    assert_eq!(
        pin_right_click_page(bar.top + bar.height - 1),
        None,
        "and so is its last"
    );
    assert_eq!(
        pin_right_click_page(bar.top - 1),
        Some(PinMenuPage::Body),
        "while the row above the bar is the window's own, without its settings"
    );

    // Pinned text (`TEXT_PREVIEW_HOLDING`): title bar -> `Chrome`; text -> `Text` (four commands
    // plus rule above the window rows). Pinned-only: hover text previews are look-only and open
    // no right-click menu.
    let _page = TextHoldingPutBack::put(true);
    let mut page = PinnedPreview::for_test();
    page.caption = pinned_caption_height(96, Some(MediaType::Text));
    let caption = page.caption;
    stand_pin(Some(page));
    assert_eq!(
        pin_right_click_page(caption - 1),
        Some(PinMenuPage::Chrome),
        "the title bar of a pinned page is the menu's"
    );
    assert_eq!(
        pin_right_click_page(caption),
        Some(PinMenuPage::Text),
        "and the text under it asks for the page's own rows above them"
    );
    assert_eq!(
        pin_right_click_page(caption + 40),
        Some(PinMenuPage::Text),
        "wherever in the text the hand is"
    );
}

/// `Plain Right Click Navigates` (`CONFIG.pin_ctrl_right_click_menu`, `Pin Mode → QoL`): with the
/// switch off `pin_right_click_answer` always returns `Menu(pin_right_click_page(y))`. With it on:
/// plain right-click on `Body` -> `Command(pin_right_click_zone(x, width))` (walk/maximize),
/// `Ctrl`+right-click -> `Menu(page)`; `Chrome` (caption, whole sound card), `Text`, and a full
/// document handed to the viewer stay `Menu`; transport bar stays `None`. Model bands go to f3d
/// before this (`pin_band_is_the_models`).
#[test]
fn a_plain_right_click_navigates_only_where_the_press_is_not_the_chromes() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _no_page = TextHoldingPutBack::put(false);

    // Zones: `side = width / 9`; `x < side` -> PreviousFile, `x > width - side` -> NextFile, else
    // Maximize; width < 9 -> side 0 -> Maximize always.
    assert_eq!(
        pin_right_click_zone(0, 900),
        PinCommand::PreviousFile,
        "the frame's left edge walks back"
    );
    assert_eq!(
        pin_right_click_zone(99, 900),
        PinCommand::PreviousFile,
        "and so does the whole left ninth"
    );
    assert_eq!(
        pin_right_click_zone(100, 900),
        PinCommand::Maximize,
        "where the left ninth ends, the middle begins"
    );
    assert_eq!(
        pin_right_click_zone(800, 900),
        PinCommand::Maximize,
        "and the right ninth begins past its own edge, not at it"
    );
    assert_eq!(
        pin_right_click_zone(801, 900),
        PinCommand::NextFile,
        "the right ninth walks on"
    );
    assert_eq!(
        pin_right_click_zone(899, 900),
        PinCommand::NextFile,
        "to the frame's right edge"
    );
    assert_eq!(
        pin_right_click_zone(0, 8),
        PinCommand::Maximize,
        "a frame too narrow for a ninth has no zones to miss with, and answers as its middle"
    );

    // Picture: switch off -> media press is `Menu(Body)`; with it on: caption -> `Menu(Chrome)`,
    // media plain -> zone `Command`, `Ctrl`+right -> `Menu(Body)`.
    let picture = PinnedPreview::for_test();
    let caption = picture.caption;
    stand_pin(Some(picture));
    let body = caption + 10;
    assert_eq!(
        pin_right_click_answer(10, body, 400, false, false),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Body)),
        "with the switch off a right-click on the media is the menu, as it always was"
    );
    assert_eq!(
        pin_right_click_answer(10, 0, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "the caption asks for its menu whatever the switch says"
    );
    assert_eq!(
        pin_right_click_answer(10, body, 400, false, true),
        Some(PinRightClickAnswer::Command(PinCommand::PreviousFile)),
        "and a plain right-click in the media's left ninth walks back"
    );
    assert_eq!(
        pin_right_click_answer(390, body, 400, false, true),
        Some(PinRightClickAnswer::Command(PinCommand::NextFile)),
        "while the right ninth walks on"
    );
    assert_eq!(
        pin_right_click_answer(200, body, 400, false, true),
        Some(PinRightClickAnswer::Command(PinCommand::Maximize)),
        "and the middle toggles the maximize"
    );
    assert_eq!(
        pin_right_click_answer(10, body, 400, true, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Body)),
        "`Ctrl`+right-click is the menu's again, on the page the press is on"
    );

    // Film transport bar: `pin_right_click_page` returns `None` first, so both plain and
    // `Ctrl`+right-click answer `None` (the seek bar's press), as before the switch.
    let mut film = PinnedPreview::for_test();
    film.transport_bar = true;
    film.transport_live = true;
    stand_pin(Some(film));
    let bar = pinned_transport_geometry().expect("a film's window carries a transport bar");
    assert_eq!(
        pin_right_click_answer(200, bar.top, 400, false, true),
        None,
        "the bar's own rows are the seek bar's, and no zone is taken from under it"
    );
    assert_eq!(
        pin_right_click_answer(200, bar.top - 1, 400, false, true),
        Some(PinRightClickAnswer::Command(PinCommand::Maximize)),
        "while the row above the bar navigates as the media does"
    );

    // Sound card: every row answers `Menu(Chrome)` with the switch on — title rows, the body, the
    // command band (`pin_audio_command_bar_band`, widened by `AUDIO_COMMAND_BAR_REVEAL_PIXELS`),
    // below it (playlist band) and left/right ninths alike; `open_pin_menu` names the band row.
    let sound = sound_pin();
    let command_row =
        pin_audio_command_bar_band(&sound).expect("a sound's card carries its command row");
    let (band_top, _) = pinned_media_band_rows(&sound);
    let title_bottom =
        band_top + audio_preview::window_button_band(sound.dpi, pinned_audio_options(&sound));
    stand_pin(Some(sound));
    assert_eq!(
        pin_right_click_answer(200, 0, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "the title rows of the card ask for its menu"
    );
    assert_eq!(
        pin_right_click_answer(200, command_row.0 + 1, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "and so does the command row the seek bar stands in"
    );
    let between = (title_bottom + command_row.0) / 2;
    assert!(
        between >= title_bottom && between < command_row.0,
        "the card has rows between its title and its command row to be tested on: {between}"
    );
    assert_eq!(
        pin_right_click_answer(200, between, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "and the card between them is the menu's too — no zone is taken from a sound's card"
    );
    assert_eq!(
        pin_right_click_answer(10, between, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "not in its left ninth either, where a picture would walk back"
    );
    assert_eq!(
        pin_right_click_answer(390, between, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "nor in its right ninth, where a picture would walk on"
    );
    assert_eq!(
        pin_right_click_answer(200, command_row.1 + 20, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "nor below the command row, where a sound's playlist band stands"
    );
    assert_eq!(
        pin_right_click_answer(200, between, 400, true, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Chrome)),
        "and `Ctrl`+right-click there is the card's menu again"
    );

    // Text page: `Menu(Text)` in every zone with the switch on or off and with `Ctrl` held — the
    // walk is the chevrons'/arrows' (`PinCommand::Previous`/`Next`, caret-aware in
    // `pin_geometry::pin_command_request`), never a right-click in the page.
    let _page = TextHoldingPutBack::put(true);
    let mut page = PinnedPreview::for_test();
    page.caption = pinned_caption_height(96, Some(MediaType::Text));
    let caption = page.caption;
    stand_pin(Some(page));
    assert_eq!(
        pin_right_click_answer(200, caption + 5, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "the text's middle asks for the page's own menu rather than maximizing"
    );
    assert_eq!(
        pin_right_click_answer(10, caption + 5, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "and its left ninth does not walk the folder under the caret"
    );
    assert_eq!(
        pin_right_click_answer(390, caption + 5, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "nor does its right ninth walk on"
    );
    assert_eq!(
        pin_right_click_answer(200, caption + 5, 400, true, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "while `Ctrl`+right-click in the text is the page's own menu"
    );
    assert_eq!(
        pin_right_click_answer(200, caption + 5, 400, false, false),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "and with the switch off it is the page's own menu, as it always was"
    );

    // Archive listing (`MediaType::Archive`): `TEXT_PREVIEW_HOLDING` still true from `_page`, so
    // `pin_right_click_page` -> `Text`; `PinMenuPage::over` keeps `Text` over Text|Archive|Peazip in
    // every zone.
    let _archive = MediaKindPutBack::put(MediaType::Archive);
    let archive_pin = PinnedPreview::for_test();
    let caption = archive_pin.caption;
    stand_pin(Some(archive_pin));
    assert_eq!(
        pin_right_click_answer(10, caption + 5, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "a plain right-click in a pinned archive's listing is the page's menu, not a walk"
    );

    // Full-mode PDF (`FullModePutBack::put(true)`, path `document.pdf`):
    // `src/engines/pdf_viewer.rs::viewer_pdf_for` is `Some` -> `pin_right_click_answer` returns
    // `Menu(Body)` in every zone. With Full Mode off the same
    // file is this app's page and navigates. The `document.docx` fixture has no landed whole
    // artifact, so `viewer_pdf_for` is `None` and it navigates even with Full Mode on.
    let _full = FullModePutBack::put(true);
    let _no_text = TextHoldingPutBack::put(false);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    let mut document = PinnedPreview::for_test();
    document.path = std::path::PathBuf::from("document.pdf");
    let caption = document.caption;
    stand_pin(Some(document));
    let body = caption + 10;
    assert_eq!(
        pin_right_click_answer(200, body, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Body)),
        "a plain right-click in a full viewer's band asks for the menu, not the maximize"
    );
    assert_eq!(
        pin_right_click_answer(10, body, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Body)),
        "and its left ninth does not walk away from the document"
    );
    {
        let _off = FullModePutBack::put(false);
        assert_eq!(
            pin_right_click_answer(200, body, 400, false, true),
            Some(PinRightClickAnswer::Command(PinCommand::Maximize)),
            "with Full Mode off the same file is one page this app drew, and navigates"
        );
        assert_eq!(
            pin_right_click_answer(390, body, 400, false, true),
            Some(PinRightClickAnswer::Command(PinCommand::NextFile)),
            "in its zones, as a picture's band does"
        );
    }
    let _office = MediaKindPutBack::put(MediaType::Office);
    let mut office = PinnedPreview::for_test();
    office.path = std::path::PathBuf::from("document.docx");
    stand_pin(Some(office));
    assert_eq!(
        pin_right_click_answer(200, body, 400, false, true),
        Some(PinRightClickAnswer::Command(PinCommand::Maximize)),
        "a Microsoft Office page resolves to no viewer file, so it navigates even with Full Mode on"
    );
}

/// Model band (`MediaType::Model`): the picture is f3d's, the caption strip is the window's.
/// `pin_band_is_the_models(y)` is `kind == Model && pinned && !collapsed && y >= pin.caption`;
/// `window_proc` forwards right/middle presses there to `f3d_player::press_the_models_band_with`
/// (right -> f3d's own menu, middle -> f3d's pan), so the window menu exists only above it.
#[test]
fn a_models_band_belongs_to_the_engine_and_its_caption_to_the_window() {
    let _room = the_room_to_itself();
    let _put_back = PutBack(take_pin_for_a_test());
    let _model = MediaKindPutBack::put(MediaType::Model);

    let model = PinnedPreview::for_test();
    let caption = model.caption;
    stand_pin(Some(model));

    assert!(!pin_band_is_the_models(0), "the title bar is the window's");
    assert!(
        !pin_band_is_the_models(caption - 1),
        "and so is its last row"
    );
    assert!(
        pin_band_is_the_models(caption),
        "the picture under it is the engine's"
    );
    assert!(
        pin_band_is_the_models(caption + 40),
        "wherever in the picture the hand is"
    );

    // Non-Model kind: `pin_band_is_the_models` is false; right press is the window menu, middle
    // falls to `DefWindowProcW`.
    let _picture = MediaKindPutBack::put(MediaType::StaticImage);
    assert!(
        !pin_band_is_the_models(caption + 40),
        "a picture is not a scene"
    );
}

/// Right-click in the text of a pinned page opens `PinMenuPage::Text` through the window's own
/// menu: `TEXT_MENU_ROWS` (`Select All`, `Copy`, `Find`, `Find Next`, rule) above the
/// `bubble_menu_rows(kind, standing=true, settings=false)` rows (same `pinned_menu_paint` panel).
#[test]
fn a_pinned_page_holds_its_own_commands_above_the_windows_rows() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::Text);
    let _page = TextHoldingPutBack::put(true);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Text) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a right-click in the text of a pinned page opens the window's own menu")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Select All",
            "Copy",
            "Find",
            "Find Next",
            "",
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "the page's own commands stand above the rows the pin shares with a bubble, and the\
         settings are the title bar's rather than the text's"
    );
    assert!(
        matches!(paint.rows[4].mark, pin_chrome::MenuMark::Separator),
        "and the rule between the two groups is drawn where the page's own rows end"
    );
    assert!(
        paint.flyout.is_none(),
        "no row of it opens a panel beside it"
    );
}

/// Page-own commands belong to the page under the right-click, not to the panel:
/// `PinMenuPage::over` keeps `Text` only over `Text|Archive|Peazip` and drops to `Body` otherwise,
/// so after a walk to a picture the panel holds `bubble_menu_rows(kind, true, false)` and a press
/// on row 0 is that row (`Next File` -> `PinCommand::NextFile`).
#[test]
fn a_walk_off_the_page_leaves_the_panel_the_windows_own_rows() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    // Picture under a panel opened as `PinMenuPage::Text`.
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 20, 20, PinMenuPage::Text) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is up")
    };
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Next File",
            "Previous File",
            "",
            "Maximize",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
        ],
        "a picture's panel holds the rows the media asks for and none of the page's"
    );

    // Press where the page's `Select All` stood: now the picture's row 0 (`Next File`).
    take_pin_command();
    let (x, y) = menu_row_point(&paint, 0);
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the panel's first row is the menu's own"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::NextFile),
        "and it is the row the picture's own menu holds there"
    );
}

/// A non-modifier key reaching a pinned window closes the card menu first (`close_pin_menu`,
/// `src/ui/preview_window/window_proc.rs` `WM_KEYDOWN`): the panel is drawn over the card and the
/// hand is back on the keyboard. `Esc` with the menu up is swallowed there (closes the menu, not
/// the pin; `src/ui/preview_window/pin_bubble.rs::pin_bubble_proc` does the same), so the next `Esc`
/// with no menu up ends the pin.
#[test]
fn a_key_puts_the_menu_away_and_escape_leaves_the_pin_standing() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    let open = || {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.point = on_screen((20, 20));
        });
        take_pin_command();
    };

    // Arrow with the panel up: `PinCommand::Next` queued as usual and panel closed first.
    open();
    unsafe { window_proc(hwnd, WM_KEYDOWN, WPARAM(VK_RIGHT.0 as usize), LPARAM(0)) };
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Next),
        "the arrow walks the folder as it always does"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the panel is put away rather than carried along"
    );

    // Escape with the panel up: swallowed after `close_pin_menu`, no `PinCommand` queued.
    open();
    unsafe { window_proc(hwnd, WM_KEYDOWN, WPARAM(VK_ESCAPE.0 as usize), LPARAM(0)) };
    assert!(
        pinned_menu_geometry().is_none(),
        "Escape puts the panel away"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and the pin it was standing over is left standing"
    );
}

/// Modifier keys never close the card menu (`src/ui/preview_window/window_proc.rs`, `WM_KEYDOWN`
/// arm skips `close_pin_menu` for Ctrl/Shift/Alt and their left/right variants): `Ctrl` is the chord
/// for `Ctrl`+right-click when
/// `Plain Right Click Navigates` is on, and Windows repeats its key-down while held. Both the first
/// press and the repeat (`lparam & KEY_REPEAT`) leave the panel up and queue nothing.
#[test]
fn holding_ctrl_does_not_put_the_menu_away() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    take_pin_command();

    // First press and auto-repeat (`KEY_REPEAT`) of each modifier: neither closes the menu nor asks
    // the pin for anything.
    for key in [VK_CONTROL, VK_LCONTROL, VK_RCONTROL] {
        for lparam in [LPARAM(0), LPARAM(KEY_REPEAT)] {
            unsafe { window_proc(hwnd, WM_KEYDOWN, WPARAM(key.0 as usize), lparam) };
            assert!(
                pin_menu_is_open(),
                "holding Ctrl leaves the menu up (key {:#x}, lparam {:#x})",
                key.0,
                lparam.0
            );
            assert!(
                pinned_menu_geometry().is_some(),
                "and the panel is still painted (key {:#x}, lparam {:#x})",
                key.0,
                lparam.0
            );
        }
    }
    assert_eq!(
        take_pin_command(),
        None,
        "and a held modifier asks the pin for nothing"
    );
}

/// Press on a row shared with the bubble (`shared_menu_row_press`): `Next File`/`Previous File`/
/// `Close` queue the same `PinCommand`s; `To Bubble` (standing-only) queues
/// `PinCommand::MinimizeToAt(Bubble, (x, y))` centred on the press point; `To Taskbar` queues
/// `PinCommand::MinimizeTo(Taskbar)` here (`shared_menu_press` injects both roads; the bubble menu
/// passes `bubble_to_taskbar` instead). The picks (`Minimize to Bubble`/`Taskbar`) write the
/// setting; the collapse rows move the pin.
#[test]
fn a_press_on_a_row_a_pin_shares_with_a_bubble_leaves_its_ask() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    // Row -> queued `PinCommand`, as the loop sees it.
    let asks = [
        ("Next File", PinCommand::NextFile),
        ("Previous File", PinCommand::PreviousFile),
        ("Close", PinCommand::Close),
        ("To Bubble", PinCommand::MinimizeTo(PinMinimizeTo::Bubble)),
        ("To Taskbar", PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
    ];

    for (label, command) in asks {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.point = on_screen((20, 20));
        });
        // Clear the queue so the read shows only this press's ask.
        take_pin_command();
        let paint = pinned_menu_geometry().expect("the menu is up");
        let (x, y) = menu_row_point(&paint, row_at(&paint.rows, label));
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on the {label} row is the menu's own"
        );
        // `To Bubble` -> `MinimizeToAt(Bubble, (x, y))`: bubble centred on the press point, not the
        // minimize button box (`src/ui/preview_window/pin_bubble.rs::collapse_pin_to_at` with
        // `Some(point)`).
        let expected = match command {
            PinCommand::MinimizeTo(PinMinimizeTo::Bubble) => {
                PinCommand::MinimizeToAt(PinMinimizeTo::Bubble, (x, y))
            }
            other => other,
        };
        assert_eq!(
            take_pin_command(),
            Some(expected),
            "the {label} row asks for what it says"
        );
        assert!(
            pinned_menu_geometry().is_none(),
            "and the menu goes away with the answer"
        );
    }
}

/// Press on either minimize-place pick (`Minimize to Bubble`/`Minimize to Taskbar`) writes
/// `CONFIG.pin_minimize_to` via `set_pin_minimize_to` (`shared_menu_row_press`, same setting the
/// tray's `Pin Mode → Minimize` writes), for a standing pin as for a bubble; it is a setting row,
/// not an ask: no `PinCommand` is queued and the menu closes.
#[test]
fn a_press_on_a_minimize_pick_writes_the_setting_the_tray_writes() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let _target = PinMinimizeToPutBack::put(PinMinimizeTo::Bubble);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    take_pin_command();
    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Minimize to Taskbar"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a pick is the menu's own"
    );
    assert_eq!(
        CONFIG.lock().map(|config| config.pin_minimize_to).ok(),
        Some(PinMinimizeTo::Taskbar),
        "the pick wrote the place the tray's own row writes"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and nothing is left with the loop: a pick is a setting rather than an ask"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the menu goes away with the pick"
    );
}

/// Pressing the shared `Pause on Minimize` check row toggles the kind's switch and keeps the panel
/// up with the new mark; no `PinCommand` is queued (handler: `shared_menu_row_press` in
/// `src/ui/preview_window/pin_bubble.rs`). The row exists only for kinds `bubble_pause_on_minimize`
/// maps to a switch (`Video`/`NativeVideo`/`Audio`), here a film.
#[test]
fn the_switch_a_pin_shares_with_a_bubble_stays_up_with_its_mark() {
    let _room = the_room_to_itself();

    let _switches = PausePreviewSettings::stood_at(true, false);
    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::Video);
    let mut film = a_picture_whose_menu_fits_the_screen();
    // `paused_at` set -> `pin_is_playing` false -> `bubble_is_playing` false -> the Toggle row
    // labels `Play` (not `Pause`) regardless of the machine's playback state.
    film.transport.paused_at = Some(0.0);
    stand_pin(Some(film));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    take_pin_command();
    let paint = pinned_menu_geometry().expect("the menu is up");
    assert!(
        paint.rows.iter().any(|row| row.label == "Play"),
        "a held film's menu offers to set it going"
    );
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Pause on Minimize"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the switch is the menu's own"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "a switch asks the loop for nothing at all"
    );
    let paint = pinned_menu_geometry().expect("the panel stays up over the switch");
    let row = row_at(&paint.rows, "Pause on Minimize");
    assert!(
        matches!(paint.rows[row].mark, pin_chrome::MenuMark::Check(false)),
        "the video's switch was on, so the press turned it off and the mark says so"
    );
}

/// A press on a menu row that falls inside the pin's caption band is answered by the row: in
/// `src/ui/preview_window/pin_input.rs::pinned_press_on` the `pinned_menu_press` arm precedes the
/// caption band arm, so `Next File` answers `PinCommand::NextFile` instead of `press_carries_the_pin`.
#[test]
fn a_press_on_a_row_over_the_title_bar_is_the_rows_own() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut pin = PinnedPreview::for_test();
    pin.content = (0, 0, 500, 420);
    let caption = pin.caption;
    stand_pin(Some(pin));

    with_pin(|pin| {
        pin.menu.open = true;
        // Menu point (0, 0) = the pin's own top-left corner (`content` starts at (0, 0)); the first
        // row band (`Next File`) lands inside the 30 px caption band.
        pin.menu.point = (0, 0);
    });
    take_pin_command();
    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Next File"));
    assert!(
        y < caption,
        "the row this test presses lies in the window's own title bar"
    );

    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a press on a row of the panel is the menu's"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::NextFile),
        "the row the hand was on is the row that answered"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the menu went away with its answer"
    );
}

/// A press on a menu row at a point outside the pin's own box is the row's: the panel floats in its
/// own window over the screen, and `pin_resize_edge` returns `None` beyond the box
/// (`x < 0 || y < 0 || x >= width || y >= height`), so the `Close` row answers, not a resize.
#[test]
fn a_press_on_a_row_outside_the_window_is_the_rows_own() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let mut pin = PinnedPreview::for_test();
    pin.content = (0, 0, 120, 120);
    stand_pin(Some(pin));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = (20, 20);
    });
    take_pin_command();
    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Close"));
    assert!(
        x >= 120 || y >= 120,
        "the row this test presses lies outside the window's own box"
    );

    assert!(
        unsafe { pinned_press(HWND(0x1000 as *mut _), x, y) },
        "a press on a row of the panel is the menu's"
    );
    assert_eq!(
        take_pin_command(),
        Some(PinCommand::Close),
        "the row the hand was on is the row that answered, outside the window and all"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the menu went away with its answer"
    );
}

/// CONTRACT: `PinMenuPaint::popup.arrow` is set from `menu_popup_from_point` ->
/// `pin_chrome::menu_flyout_tier` even with `flyout: None`, so a door row shows its arrow before
/// the flyout is up; `PinMenuPaint::flyout` (panel, rows, hover) exists only while one of
/// `PinMenu::{end_of_file,hover_seek,pin_mode_seek}` is set. Here: Pin Mode Seek flyout, rows
/// `SEEK_CHOICES`, arrow unchanged by opening and matching the flyout's side.
#[test]
fn the_menu_carries_its_arrow_with_the_flyout_down() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };

    // Flyout down: arrow already names the side the flyout will open on (not `MenuArrow::None`).
    assert_ne!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::None,
        "the Seek row carries its arrow with the flyout down"
    );

    // No flyout flag set -> `PinMenuPaint::flyout` is `None` (no panel, no rows).
    assert!(
        paint.flyout.is_none(),
        "the flyout's panel is carried only while the flyout is up"
    );

    // Flyout up: its rows are carried; arrow is still the one the closed menu had and names its side.
    let arrow = paint.popup.arrow;
    with_pin(|pin| pin.menu.pin_mode_seek = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the flyout is up")
    };
    assert_eq!(
        flyout.rows.len(),
        4,
        "the flyout's rows are carried while the flyout is up"
    );
    assert_eq!(
        paint.popup.arrow, arrow,
        "the arrow does not move when the flyout comes up"
    );
    match paint.popup.arrow {
        pin_chrome::MenuArrow::Right => assert!(
            flyout.popup.panel.left >= paint.popup.panel.right,
            "the flyout opens on the arrow's side, right"
        ),
        pin_chrome::MenuArrow::Left => assert!(
            flyout.popup.panel.right <= paint.popup.panel.left,
            "the flyout opens on the arrow's side, left"
        ),
        pin_chrome::MenuArrow::None => {
            panic!("the Seek row carries an arrow while the menu is up")
        }
    }
}

/// A press on the `End of File` door row opens its flyout without closing the menu: the flyout sits
/// at `popup.panel.right + MENU_PANEL_GAP_PIXELS` (4 px at 96 dpi), top-aligned with the door row's
/// band, and the main panel keeps all its rows. GOTCHA: the test name says "Jump" (a choice inside
/// the flyout); the press lands on the door row.
#[test]
fn a_press_on_the_jump_row_opens_its_flyout_and_keeps_the_menu_up() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    assert!(paint.flyout.is_none(), "the menu opens on its main page");

    // Middle of the End of File door row, looked up by label (`menu_row_point`).
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "End of File"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the End of File row is the menu's own"
    );

    // Door press returned `true`: panel stays up, flyout hangs from the pressed row's band top.
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up")
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the press opened the flyout")
    };
    assert_eq!(
        flyout.popup.panel.top,
        paint.popup.bands[row_at(&paint.rows, "End of File")].top,
        "the End of File flyout is top-aligned with the row it was opened from"
    );
    assert_eq!(
        flyout.popup.panel.left,
        paint.popup.panel.right + 4,
        "and it sits beside the menu it came from"
    );
    assert_ne!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::None,
        "the End of File row carries the arrow a door carries, whether the flyout is up or not"
    );
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Playlist",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
            "",
            "Play",
            "Next File",
            "Previous File",
            "",
            "Shuffle",
            "End of File",
            "Hover Seek",
            "Pin Mode Seek",
            "",
            "Open in Default App",
            "Open With...",
            "Open Path",
            "Details...",
        ]
    );
}

/// A press on the `Shuffle` check row flips `pin_mode_audio_shuffle` (`toggle_pin_audio_shuffle`
/// writes `CONFIG` and calls `save()`), queues no `PinCommand`, and keeps the panel up so the next
/// paint shows the new `MenuMark::Check`. Doors, `Playlist`, rules and the disabled `Detach` also
/// keep the panel up (`card_menu_press`); `ConfigFilePutBack` gives the press a private config
/// folder so the machine's own config.ini is untouched.
#[test]
fn a_press_on_the_shuffle_row_turns_it_over_and_writes_it_down() {
    let _room = the_room_to_itself();

    let _file = ConfigFilePutBack::take();
    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };

    // Middle of the Shuffle check row (after the playback rule, before the three door rows).
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Shuffle"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the Shuffle row is the menu's own"
    );

    // CONFIG holds the flipped setting (MenuSettings::put stood it at false).
    assert!(
        CONFIG
            .lock()
            .expect("the configuration")
            .pin_mode_audio_shuffle,
        "the walk was in the folder's own order, so the press turned the shuffle on"
    );
    // And the saved file agrees: `AppConfig::load()` reads the path `ConfigFilePutBack`'s private
    // folder gave the press (only when a config path exists).
    if crate::config::config::AppConfig::config_path().is_some() {
        assert!(
            crate::config::config::AppConfig::load().pin_mode_audio_shuffle,
            "the file the press wrote holds the setting turned over"
        );
    }

    // `menu_rows` reads `pin_audio_shuffle` live -> Shuffle row is now `Check(true)`.
    let rows = menu_rows(false);
    assert!(
        matches!(
            rows[row_at(&rows, "Shuffle")].mark,
            pin_chrome::MenuMark::Check(true)
        ),
        "the Shuffle row is ticked now"
    );

    // Panel stayed up (`card_menu_press` Shuffle arm returns `true`) and opened no flyout.
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the panel is left up by the press that answered it")
    };
    assert!(
        paint.flyout.is_none(),
        "and no flyout comes with it: the check row opens nothing"
    );
}

/// Flyout side comes from where the menu panel stands in the display work area, not the card box:
/// `pinned_menu_paint` places in `work_area_at(point)` and `pin_chrome::menu_flyout_tier` picks the
/// side. A menu opened at (120, 120) opens its flyout right (`MenuArrow::Right`); one at the work
/// area's right edge is clamped and flips left (`MenuArrow::Left`), staying inside the screen.
#[test]
fn the_flyout_opens_right_of_the_menu_unless_the_screens_right_edge_says_otherwise() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    let screen = work_area_at(0, 0);

    // Open at (120, 120): work area to the right -> arrow Right, flyout right of the menu.
    unsafe { open_pin_menu(hwnd, 120, 120, PinMenuPage::Chrome) };
    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    assert!(
        unsafe { pinned_menu_press(hwnd, x, y) },
        "a press on the Pin Mode Seek row is the menu's own"
    );
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    assert_eq!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::Right,
        "the Pin Mode Seek row's door points at the flyout on its right"
    );
    assert!(
        flyout.popup.panel.left >= paint.popup.panel.right,
        "and the flyout stands right of the menu it came from"
    );

    // Open at screen.right - 2: no right room -> arrow Left, flyout left; menu stays clamped at
    // the right edge.
    unsafe { open_pin_menu(hwnd, screen.right - 2, screen.top + 20, PinMenuPage::Chrome) };
    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    assert!(
        unsafe { pinned_menu_press(hwnd, x, y) },
        "a press on the Pin Mode Seek row is the menu's own"
    );
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    assert_eq!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::Left,
        "the Pin Mode Seek row's door points at the flyout on its left near the screen's own edge"
    );
    assert!(
        flyout.popup.panel.right <= paint.popup.panel.left,
        "and the flyout stands left of the menu it came from"
    );
    assert!(
        paint.popup.panel.right <= screen.right,
        "and the menu itself is still held inside the screen"
    );
}

/// A press on an End of File flyout row writes that choice (`set_pin_audio_end_of_file` ->
/// `pin_mode_audio_end_of_file` in `CONFIG` + config.ini) and closes both panels: same contract as
/// `the_flyout_s_rows_answer_presses` for the seek flyout. Here `Loop` was in force, so `Jump`
/// (`PinEndOfFile::Continue`) is chosen and the `Bullet` moves to it.
#[test]
fn a_press_on_an_end_of_file_choice_sets_it_and_puts_the_menu_away() {
    let _room = the_room_to_itself();

    let _file = ConfigFilePutBack::take();
    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.end_of_file = true;
    });
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the end-of-file flyout is up")
    };

    // Row looked up by label (`Jump` = Continue; `Loop` is in force); point from its laid-out
    // band via `flyout_row_point`.
    let jump_row = flyout
        .rows
        .iter()
        .position(|row| row.label == "Jump")
        .expect("the end-of-file flyout lists Jump");
    let (x, y) = flyout_row_point(flyout, jump_row);
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a row of the flyout is the menu's own"
    );

    assert_eq!(
        CONFIG
            .lock()
            .expect("the configuration")
            .pin_mode_audio_end_of_file,
        PinEndOfFile::Continue,
        "the press chose Jump, so the pin steps on at the end of a file now"
    );
    if crate::config::config::AppConfig::config_path().is_some() {
        assert_eq!(
            crate::config::config::AppConfig::load().pin_mode_audio_end_of_file,
            PinEndOfFile::Continue,
            "the file the press wrote holds the choice made"
        );
    }

    let rows = end_of_file_rows();
    let marked = rows
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked
            .and_then(|index| rows.get(index))
            .map(|row| row.label.as_str()),
        Some("Jump"),
        "Jump is the end of file in force now"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the whole menu goes away with the choice"
    );
}

/// A press on a screen point outside both menu panels closes the menu: `menu_row_at` finds no row,
/// the press handler returns `false`, and `pinned_menu_press` clears `pin.menu.open` (the press is
/// still consumed). Panel pads count as outside.
#[test]
fn a_press_outside_the_panel_puts_it_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };

    // Point 10 px left of the panel at the first row's band height: no panel, no row.
    let x = paint.popup.panel.left - 10;
    let y = paint.popup.rows_top + paint.popup.row_height / 2;
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand off the panel is still the menu's to answer"
    );
    assert!(pinned_menu_geometry().is_none(), "so the panel is put away");
}

/// Menu rows that act on the pin queue a `PinCommand` for the preview loop and close the menu:
/// `To Bubble` -> `MinimizeToAt(Bubble, press point)`, `To Taskbar` -> `MinimizeTo(Taskbar)`,
/// `Close` -> `Close`, `Play` -> `TogglePlayback`, `Next File`/`Previous File` ->
/// `NextFile`/`PreviousFile` (always-walk, see `src/ui/preview_window/pin_lifecycle.rs::PinCommand`).
#[test]
fn the_rows_that_do_something_leave_their_ask_with_the_loop() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // Row label -> queued PinCommand (To Bubble's point form is built after the press).
    let asks = [
        ("To Bubble", PinCommand::MinimizeTo(PinMinimizeTo::Bubble)),
        ("To Taskbar", PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        ("Close", PinCommand::Close),
        ("Play", PinCommand::TogglePlayback),
        ("Next File", PinCommand::NextFile),
        ("Previous File", PinCommand::PreviousFile),
    ];

    for (label, command) in asks {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.point = on_screen((20, 20));
        });
        // Drain the queue first so take_pin_command reads only this press's ask.
        take_pin_command();
        let paint = pinned_menu_geometry().expect("the menu is up");
        let (x, y) = menu_row_point(&paint, row_at(&paint.rows, label));
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on the {label} row is the menu's own"
        );
        // To Bubble carries the press point: card_menu_press queues MinimizeToAt(Bubble, (x, y))
        // and collapse_pin_to_at centres the bubble on it (`src/ui/preview_window/pin_bubble.rs`).
        let expected = match command {
            PinCommand::MinimizeTo(PinMinimizeTo::Bubble) => {
                PinCommand::MinimizeToAt(PinMinimizeTo::Bubble, (x, y))
            }
            other => other,
        };
        assert_eq!(
            take_pin_command(),
            Some(expected),
            "the {label} row asks for what it says"
        );
        assert!(
            pinned_menu_geometry().is_none(),
            "and the menu goes away with the card it was opened over"
        );
    }
}

/// A rule row (`Separator`) is not actionable: a press queues no `PinCommand` and keeps the menu
/// up (`card_menu_press` maps `PinMenuRow::Separator` to `true`).
#[test]
fn a_press_on_a_rule_is_nothing_at_all() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    take_pin_command();
    let paint = pinned_menu_geometry().expect("the menu is up");
    // First empty-label row = PIN_MENU_ROWS[1] (`Separator` after `Playlist`, before `Detach`), not
    // the rule between the ways out and playback.
    let rule = paint
        .rows
        .iter()
        .position(|row| row.label.is_empty())
        .expect("the menu holds a rule between two of its groups");
    let (x, y) = menu_row_point(&paint, rule);
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a rule is the menu's own"
    );
    assert!(
        pinned_menu_geometry().is_some(),
        "and the menu stays up over a rule"
    );
    assert_eq!(
        take_pin_command(),
        None,
        "and a rule asks for nothing at all"
    );
}

/// The `Pin Mode Seek` flyout is placed beside the main panel: left = `popup.panel.right + 4`
/// (`MENU_PANEL_GAP_PIXELS` at 96 dpi), top = the `Pin Mode Seek` row's band top, both inside the
/// work area. Rows are `SEEK_CHOICES` in tray order (Remember, From the Start, From the Middle,
/// Random); the in-force choice (`pin_mode_audio_seek` = Middle) carries `MenuMark::Bullet`.
#[test]
fn the_seek_row_opens_its_flyout_beside_the_menu() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Middle, PinEndOfFile::Continue, true);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.pin_mode_seek = true;
    });

    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the Pin Mode Seek row puts the flyout up")
    };

    // Flyout sits right of the main panel (`MENU_PANEL_GAP_PIXELS` gap) and hangs from the
    // `Pin Mode Seek` row's band top (`menu_flyout_from_menu` hang_row).
    assert_eq!(
        flyout.popup.panel.left,
        paint.popup.panel.right + 4,
        "the flyout sits right of the menu's own right edge"
    );
    assert_eq!(
        flyout.popup.panel.top,
        paint.popup.bands[row_at(&paint.rows, "Pin Mode Seek")].top,
        "the flyout is top-aligned with the Pin Mode Seek row"
    );

    // Both panels stay inside the work area of `pin.menu.point`: placement box is
    // `work_area_at`, not the card box, so a menu taller than the card keeps every row
    // (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint`).
    let screen = work_area_at(0, 0);
    assert!(
        paint.popup.panel.left >= screen.left,
        "the menu is inside the screen"
    );
    assert!(
        paint.popup.panel.right <= screen.right,
        "and uncovered to its right"
    );
    assert!(
        flyout.popup.panel.right <= screen.right,
        "the flyout is inside the screen"
    );
    assert!(
        flyout.popup.panel.bottom <= screen.bottom,
        "and so is its bottom"
    );

    // `SEEK_CHOICES` order; `Bullet` marks the current `pin_mode_audio_seek` (Middle -> index 2).
    let labels: Vec<&str> = flyout.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        ["Remember", "From the Start", "From the Middle", "Random"]
    );
    let marked = flyout
        .rows
        .iter()
        .position(|row| matches!(row.mark, pin_chrome::MenuMark::Bullet));
    assert_eq!(
        marked,
        Some(2),
        "the pin plays from the middle, so that choice is the one marked"
    );
}

/// Each flyout row answers a press as its own choice: the pressed row's `SEEK_CHOICES` value is
/// written to `pin_mode_audio_seek` (`set_pin_mode_audio_seek` saves) and both panels close. The
/// row index is the choice index directly (flyouts carry no separator, see `card_menu_press`).
#[test]
fn the_flyout_s_rows_answer_presses() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Remember, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // `SEEK_CHOICES` order = the flyout's row order.
    let choices = [
        AudioSeek::Remember,
        AudioSeek::Start,
        AudioSeek::Middle,
        AudioSeek::Random,
    ];

    for (index, choice) in choices.into_iter().enumerate() {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.pin_mode_seek = true;
        });
        let Some(paint) = pinned_menu_geometry() else {
            panic!("a menu that is up is painted");
        };
        let Some(flyout) = paint.flyout.as_ref() else {
            panic!("the flyout is up")
        };

        // Row `index` centre: flyout rows are uniform (`row_height`, no separators).
        let x = (flyout.popup.panel.left + flyout.popup.panel.right) / 2;
        let y = flyout.popup.rows_top
            + index as i32 * flyout.popup.row_height
            + flyout.popup.row_height / 2;
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a press on the flyout's row {index} is the menu's own"
        );

        assert_eq!(
            CONFIG
                .lock()
                .expect("the configuration")
                .pin_mode_audio_seek,
            choice,
            "the choice pressed is the one the pin plays by"
        );
        assert!(
            pinned_menu_geometry().is_none(),
            "and the menu goes away with the answer"
        );
    }
}

/// A flyout choice is persisted: `set_pin_mode_audio_seek` writes `CONFIG` and calls `save()` into
/// the private config folder `ConfigFilePutBack` provides, so `AppConfig::load()` sees `Random`;
/// the press closes both panels (the flyout is part of the menu, not a separate popup).
#[test]
fn a_choice_made_in_the_flyout_is_written_down_and_puts_the_whole_menu_away() {
    let _room = the_room_to_itself();

    let _file = ConfigFilePutBack::take();
    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.pin_mode_seek = true;
    });
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the flyout is up")
    };

    // Flyout row 3 centre = Random.
    let x = (flyout.popup.panel.left + flyout.popup.panel.right) / 2;
    let y = flyout.popup.rows_top + 3 * flyout.popup.row_height + flyout.popup.row_height / 2;
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a row of the flyout is the menu's own"
    );

    // CONFIG.pin_mode_audio_seek now holds the pressed choice...
    assert_eq!(
        CONFIG
            .lock()
            .expect("the configuration")
            .pin_mode_audio_seek,
        AudioSeek::Random,
        "the pin played from the start, so the press chose Random"
    );
    // ...and so does the saved file read back through `AppConfig::load()` when a config path exists.
    if crate::config::config::AppConfig::config_path().is_some() {
        assert_eq!(
            crate::config::config::AppConfig::load().pin_mode_audio_seek,
            AudioSeek::Random,
            "the file the press wrote holds the choice made"
        );
    }

    // Both panels closed: `pinned_menu_geometry()` is `None`.
    assert!(
        pinned_menu_geometry().is_none(),
        "the whole menu goes away with the choice"
    );
}

#[test]
fn a_choice_made_in_the_hover_seek_flyout_sets_hover_audio_seek() {
    let _room = the_room_to_itself();

    let _file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    if let Ok(mut config) = CONFIG.lock() {
        config.audio_seek = AudioSeek::Start;
    }

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.hover_seek = true;
    });
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the flyout is up")
    };

    // Flyout row 3 centre = Random (hover seek rows share `SEEK_CHOICES` order).
    let x = (flyout.popup.panel.left + flyout.popup.panel.right) / 2;
    let y = flyout.popup.rows_top + 3 * flyout.popup.row_height + flyout.popup.row_height / 2;
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a row of the hover seek flyout is the menu's own"
    );

    assert_eq!(
        CONFIG.lock().expect("the configuration").audio_seek,
        AudioSeek::Random,
        "the press chose Random for hover audio seek"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "the menu goes away with the choice"
    );
}

/// A press on the `Pin Mode Seek` door row opens its flyout and keeps the main panel up on all its
/// rows (the full label list is asserted); unlike the hover road, no rest delay is involved
/// (`card_menu_press` door arms set the flag and return `true`).
#[test]
fn a_press_on_the_seek_row_opens_its_flyout_and_keeps_the_menu_up() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    assert!(paint.flyout.is_none(), "the menu opens on its main page");

    // Middle of the Pin Mode Seek row: last of `PIN_MENU_ROWS`' settings (door) rows.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the Pin Mode Seek row is the menu's own"
    );

    // Main panel still up with all rows; flyout is up beside it.
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up")
    };
    assert!(paint.flyout.is_some(), "the press opened the flyout");
    let labels: Vec<&str> = paint.rows.iter().map(|row| row.label.as_str()).collect();
    assert_eq!(
        labels,
        [
            "Playlist",
            "",
            "Detach Window",
            "To Bubble",
            "To Taskbar",
            "Close",
            "",
            "Play",
            "Next File",
            "Previous File",
            "",
            "Shuffle",
            "End of File",
            "Hover Seek",
            "Pin Mode Seek",
            "",
            "Open in Default App",
            "Open With...",
            "Open Path",
            "Details...",
        ]
    );
}

#[test]
fn a_press_on_the_hover_seek_row_opens_its_flyout_and_keeps_the_menu_up() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| pin.menu.open = true);
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    assert!(paint.flyout.is_none(), "the menu opens on its main page");

    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Hover Seek"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the Hover Seek row is the menu's own"
    );

    let Some(paint) = pinned_menu_geometry() else {
        panic!("the menu is still up")
    };
    assert!(paint.flyout.is_some(), "the press opened the flyout");
    assert_eq!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::Right,
        "the door arrow points right"
    );
}

/// The three file rows (`Open in Default App`, `Open With...`, `Open Path`) only arm
/// `pin.menu.hand_off` on press: the menu closes, the pin stays, and no `PIN_END_REQUESTED` is
/// raised yet. The hand-off itself runs on release (`pin_menu_hand_off_release`) so no window is
/// raised under a still-down mouse button that would take the release as its own click.
#[test]
fn a_press_on_any_of_the_three_file_rows_waits_for_the_release() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    let previous_end = PIN_END_REQUESTED.swap(false, Ordering::SeqCst);

    for (label, hand_off) in [
        ("Open in Default App", PinMenuHandOff::DefaultApp),
        ("Open With...", PinMenuHandOff::OpenWithList),
        ("Open Path", PinMenuHandOff::OpenPath),
    ] {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.hand_off = None;
        });
        let Some(paint) = pinned_menu_geometry() else {
            panic!("a menu that is up is painted");
        };
        let (x, y) = menu_row_point(&paint, row_at(&paint.rows, label));
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on the {label} row is the menu's own"
        );

        assert!(
            pinned_menu_geometry().is_none(),
            "{label}: the menu goes away as a choice's does"
        );
        assert_eq!(
            pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.menu.hand_off)),
            Some(hand_off),
            "{label}: the release is what makes the hand-off"
        );
        assert!(
            !PIN_END_REQUESTED.load(Ordering::SeqCst),
            "{label}: the pin is asked for its end on the release, not on the press"
        );
    }

    PIN_END_REQUESTED.store(previous_end, Ordering::SeqCst);
}

/// With a flyout up, a press outside both panels closes the whole menu: left of the main panel, in
/// the gap between the panels (`menu.panel.right + 2`, inside the 4 px gap), and below the flyout
/// are all outside `menu_row_at`, so `pinned_menu_press` clears `pin.menu.open`.
#[test]
fn a_press_outside_both_panels_puts_the_whole_menu_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.pin_mode_seek = true;
    });
    let Some(paint) = pinned_menu_geometry() else {
        panic!("a menu that is up is painted");
    };
    let Some(flyout) = paint.flyout.as_ref() else {
        panic!("the flyout is up")
    };

    // Three points outside both panels: left of the menu (first-row height), in the gap
    // (`panel.right + 2 < flyout.left`), below the flyout.
    let first_row = paint.popup.rows_top + paint.popup.row_height / 2;
    let presses = [
        (paint.popup.panel.left - 10, first_row),
        (paint.popup.panel.right + 2, first_row),
        (
            (flyout.popup.panel.left + flyout.popup.panel.right) / 2,
            flyout.popup.panel.bottom + 10,
        ),
    ];
    for (x, y) in presses {
        with_pin(|pin| {
            pin.menu.open = true;
            pin.menu.pin_mode_seek = true;
        });
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand off both panels is still the menu's to answer"
        );
        assert!(
            pinned_menu_geometry().is_none(),
            "so the whole menu is put away"
        );
    }
}

/// Screen point for a point inside the sound-card pin: `a_sound_card_whose_menu_fits_the_screen`
/// sets `content` to `(100, 100, 500, 420)`, so its box starts at (100, 100). `client_to_screen`
/// is the app's conversion; test HWNDs fall back to identity. Panels are painted in screen
/// coordinates in their own window (`src/ui/preview_window/pin_menu_window.rs`).
fn on_screen(point: (i32, i32)) -> (i32, i32) {
    (100 + point.0, 100 + point.1)
}

/// Centre of row `index` of the main panel, read from the laid-out band (`MenuRowBand::answers`,
/// `band.top + band.height / 2`) instead of `rows_top + index * row_height`: separator bands are
/// half height, so arithmetic drifts after every rule. UNIT: screen px (panel space, see
/// `pinned_menu_paint`).
fn menu_row_point(paint: &PinMenuPaint, index: usize) -> (i32, i32) {
    let band = paint
        .popup
        .bands
        .iter()
        .find(|band| band.answers == index)
        .unwrap_or_else(|| panic!("the menu lays the row a hand counts {index} out in a band"));

    (
        (paint.popup.panel.left + paint.popup.panel.right) / 2,
        band.top + band.height / 2,
    )
}

/// `Detach Window` stays listed but faded (`MenuRow::disabled`) once the window is a detached
/// window of its own: it keeps its row index in both row sets (the card's `menu_rows` and the
/// shared `bubble_menu_rows` list), with `disabled` set only on that row (see
/// `pin_chrome::MenuRow::disabled`, `crate::app::detach`).
#[test]
fn a_detached_window_lists_its_own_hand_off_faded() {
    // Card row list (`menu_rows(detached)`): same labels in order; `Detach Window` is the only row
    // whose `disabled` flips with `detached`.
    let of_a_pin = menu_rows(false);
    let of_a_window_of_its_own = menu_rows(true);
    assert!(
        !of_a_pin[row_at(&of_a_pin, "Detach Window")].disabled,
        "a pin hands the window it is standing in on"
    );
    for (row, own) in of_a_pin.iter().zip(&of_a_window_of_its_own) {
        assert_eq!(
            row.label, own.label,
            "a window of its own lists the same rows"
        );
        assert_eq!(
            own.disabled,
            row.label == "Detach Window",
            "and gives up the hand-off alone: {}",
            row.label
        );
    }

    // Same property in the shared `bubble_menu_chrome_rows` list (bubble menus and non-card pinned
    // windows: `src/ui/preview_window/pin_bubble.rs::bubble_menu_chrome_rows`), here for an `Audio`
    // bubble.
    let bubble_of_a_pin =
        bubble_menu_chrome_rows(Some(MediaType::Audio), false, false, true, false, false);
    let bubble_of_an_own =
        bubble_menu_chrome_rows(Some(MediaType::Audio), false, false, true, false, true);
    assert!(
        !bubble_of_a_pin[row_at(&bubble_of_a_pin, "Detach Window")].disabled,
        "a bubble is a pin too, and hands its window on"
    );
    for (row, own) in bubble_of_a_pin.iter().zip(&bubble_of_an_own) {
        assert_eq!(
            row.label, own.label,
            "a window of its own lists the same rows"
        );
        assert_eq!(
            own.disabled,
            row.label == "Detach Window",
            "and gives up the hand-off alone: {}",
            row.label
        );
    }
}

/// Index of the row whose label is `label` in `rows`; panics if absent. Rows are looked up by
/// label because a painted index shifts when another row is added above it (order comes from
/// `src/ui/preview_window/pin_menu.rs::PIN_MENU_ROWS` or `bubble_menu_rows`).
fn row_at(rows: &[pin_chrome::MenuRow], label: &str) -> usize {
    rows.iter()
        .position(|row| row.label == label)
        .unwrap_or_else(|| panic!("the menu holds the {label} row"))
}

/// Centre of row `index` of a flyout panel, read from its laid-out band (`band.answers`) rather
/// than row-height arithmetic. UNIT: screen px, like `menu_row_point` (aims presses/hover at
/// flyout rows).
fn flyout_row_point(flyout: &PinMenuFlyout, index: usize) -> (i32, i32) {
    let band = flyout
        .popup
        .bands
        .iter()
        .find(|band| band.answers == index)
        .unwrap_or_else(|| panic!("the flyout lays the row a hand counts {index} out in a band"));

    (
        (flyout.popup.panel.left + flyout.popup.panel.right) / 2,
        band.top + band.height / 2,
    )
}

/// Centre of row `index` of the bubble's menu, read from `BUBBLE_MENU`'s laid-out band
/// (`MenuRowBand::answers`; same lookup as `menu_row_point`). UNIT: bubble-window px, not screen
/// px: `bubble_menu_press` hit-tests `menu.popup` in window coordinates.
fn bubble_row_point(index: usize) -> (i32, i32) {
    let menu = BUBBLE_MENU.lock().expect("the bubble's menu");
    let menu = menu.as_ref().expect("the bubble's menu is up");
    let band = menu
        .popup
        .bands
        .iter()
        .find(|band| band.answers == index)
        .unwrap_or_else(|| panic!("the panel lays the row a hand counts {index} out in a band"));

    (
        (menu.popup.panel.left + menu.popup.panel.right) / 2,
        band.top + band.height / 2,
    )
}

/// Advance the pin chrome tick at screen cursor `cursor` / `now` (`refresh_pin_chrome` ->
/// `refresh_pin_menu`); returns whether any menu state changed (repaint owed).
fn tick(cursor: Option<(i32, i32)>, now: Instant) -> bool {
    pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, now, cursor))
        })
        .unwrap_or(false)
}

/// Whether the standing pin's `Pin Mode Seek` flyout flag is set (`pin.menu.pin_mode_seek`).
fn flyout_is_up() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.pin_mode_seek))
        .unwrap_or(false)
}

/// Hovering the `Pin Mode Seek` door row opens its flyout only after `PIN_MENU_HOVER_DELAY`
/// (150 ms): the first tick records `pin_mode_seek_since`, ticks before the delay keep it closed,
/// and the tick at/past the delay opens it and reports a repaint-worthy change.
#[test]
fn hovering_the_seek_row_opens_the_flyout_after_a_short_delay() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    let paint = pinned_menu_geometry().expect("the menu is up");
    let seek = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));

    let t0 = Instant::now();

    // First tick on the row starts the timer; +100 ms is still under the 150 ms delay -> closed.
    tick(Some(seek), t0);
    assert!(!flyout_is_up(), "the flyout waits for the hover delay");
    tick(Some(seek), t0 + Duration::from_millis(100));
    assert!(
        !flyout_is_up(),
        "the flyout is not up before the delay has elapsed"
    );

    // +200 ms >= 150 ms: opens and returns true (state changed).
    assert!(
        tick(Some(seek), t0 + Duration::from_millis(200)),
        "the flyout opening is a change worth a repaint"
    );
    assert!(flyout_is_up(), "the flyout opens after the delay");
}

/// Leaving the door row before the delay clears its timer (`pin_mode_seek_since = None`): a passing
/// hand opens nothing. GOTCHA: the end-of-file door row has its own timer, so resting on it past
/// the delay opens the End of File flyout while `pin_mode_seek` stays false (the flag
/// `flyout_is_up` reads).
#[test]
fn leaving_the_seek_row_before_the_delay_cancels_its_flyout() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    let paint = pinned_menu_geometry().expect("the menu is up");
    let seek = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    let end_of_file = menu_row_point(&paint, row_at(&paint.rows, "End of File"));

    let t0 = Instant::now();
    tick(Some(seek), t0);
    // Pointer moves to End of File at +50 ms: Pin Mode Seek timer cleared, flyout not up.
    tick(Some(end_of_file), t0 + Duration::from_millis(50));
    assert!(!flyout_is_up(), "it did not open before the delay");

    // +400 ms resting on End of File: Pin Mode Seek stays down (its timer was cancelled, not paused).
    tick(Some(end_of_file), t0 + Duration::from_millis(400));
    assert!(
        !flyout_is_up(),
        "leaving the Seek row before the delay cancels the flyout"
    );
}

/// An open flyout is kept while the pointer is on its door row, on the flyout's own rows, or in the
/// gap corridor between the panels (`src/text/pin_chrome/menu.rs::menu_flyout_gap_holds`); hovering
/// another main row or moving off the menu entirely closes it (`refresh_pin_menu`).
#[test]
fn the_flyout_stays_up_across_the_gap_and_hides_on_another_row() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });

    // Open via rest on the Pin Mode Seek row: tick at t0 starts timer, +200 ms opens.
    let paint = pinned_menu_geometry().expect("the menu is up");
    let seek = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    let t0 = Instant::now();
    tick(Some(seek), t0);
    tick(Some(seek), t0 + Duration::from_millis(200));
    assert!(flyout_is_up(), "the flyout opened");

    // On a flyout row: hover_flyout keeps the flyout up.
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    let on_flyout = (
        (flyout.popup.panel.left + flyout.popup.panel.right) / 2,
        flyout.popup.rows_top + flyout.popup.row_height / 2,
    );
    tick(Some(on_flyout), t0 + Duration::from_millis(300));
    assert!(flyout_is_up(), "the flyout stays up under the pointer");

    // In the gap between panels, at the door row's height: gap corridor keeps it up.
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    let gap = (
        (paint.popup.panel.right + flyout.popup.panel.left) / 2,
        menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek")).1,
    );
    tick(Some(gap), t0 + Duration::from_millis(400));
    assert!(
        flyout_is_up(),
        "the flyout stays up while the pointer crosses the gap"
    );

    // On another main row (End of File): closes and reports the change.
    let end_of_file = menu_row_point(&paint, row_at(&paint.rows, "End of File"));
    assert!(
        tick(Some(end_of_file), t0 + Duration::from_millis(500)),
        "the flyout going is a change worth a repaint"
    );
    assert!(
        !flyout_is_up(),
        "the flyout hides when the pointer hovers another row"
    );

    // Re-opened, then pointer at (-1000, -1000): off the menu closes it.
    let seek = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    tick(Some(seek), t0 + Duration::from_millis(600));
    tick(Some(seek), t0 + Duration::from_millis(800));
    assert!(flyout_is_up(), "the flyout opened again");
    tick(Some((-1000, -1000)), t0 + Duration::from_millis(900));
    assert!(
        !flyout_is_up(),
        "the flyout hides when the pointer leaves the menu entirely"
    );
}

/// The hover wash row follows the pointer: `refresh_pin_menu` sets `hover_main` from `menu_row_at`
/// on the main panel and `hover_flyout` from the flyout's panel, each `None` off rows.
#[test]
fn the_row_under_the_pointer_is_the_row_that_is_washed() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.point = on_screen((20, 20));
    });
    let paint = pinned_menu_geometry().expect("the menu is up");
    let seek_row = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    let t0 = Instant::now();

    assert!(
        tick(Some(seek_row), t0),
        "the row under the pointer is a change worth a repaint"
    );
    let paint = pinned_menu_geometry().expect("the menu is up");
    assert_eq!(
        paint.hover,
        Some(row_at(&paint.rows, "Pin Mode Seek")),
        "the Seek row is the one the pointer is on"
    );
    assert!(
        paint.flyout.is_none(),
        "the flyout is down on the main page"
    );

    // With the flyout up, a tick over its third row sets flyout.hover = Some(2).
    with_pin(|pin| pin.menu.pin_mode_seek = true);
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    let choice = (
        (flyout.popup.panel.left + flyout.popup.panel.right) / 2,
        flyout.popup.rows_top + 2 * flyout.popup.row_height + flyout.popup.row_height / 2,
    );
    tick(Some(choice), t0 + Duration::from_millis(50));
    let paint = pinned_menu_geometry().expect("the menu is up");
    assert_eq!(
        paint.flyout.as_ref().expect("the flyout is up").hover,
        Some(2),
        "the flyout's third row is the one the pointer is on"
    );
}

/// The Explorer hook's dismiss ask (`request_pin_menu_dismiss` -> `PIN_MENU_DISMISS_REQUESTED`)
/// is taken on the preview loop tick by `take_pin_menu_dismiss`: it closes the whole menu (both
/// panels) and leaves the pin standing. With no ask set it returns `false` and leaves an open menu
/// untouched.
#[test]
fn the_loop_takes_a_foreign_press_ask_and_puts_the_menu_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // Drain any stale ask left by an earlier test.
    take_pin_menu_dismiss();

    // Menu up with its flyout: both panels must go when the ask is taken.
    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.pin_mode_seek = true;
    });
    assert!(pinned_menu_geometry().is_some(), "the menu is up");

    // No ask set: take_pin_menu_dismiss returns false; menu stays.
    assert!(
        !take_pin_menu_dismiss(),
        "with no ask there is nothing for the loop to close"
    );
    assert!(pinned_menu_geometry().is_some(), "so the menu stays up");

    // Publish the hook ask (request_pin_menu_dismiss): the next take closes it.
    request_pin_menu_dismiss();
    assert!(
        take_pin_menu_dismiss(),
        "the ask is taken and the menu is the thing it closes"
    );
    assert!(pinned_menu_geometry().is_none(), "both panels are away");
    assert!(pinned(), "and the pin that was standing is left standing");
}

/// `take_pin_menu_dismiss` also closes the bubble's own menu: after clearing the card menu it calls
/// `close_pin_bubble_menu`. WHY: a press the hook reads on another window (browser, desktop) is
/// outside the bubble too (`pin_menu_dismiss_ask` in
/// `src/shell/explorer_hook/window_state.rs`), and the bubble window never receives it to dismiss
/// itself.
#[test]
fn the_same_ask_puts_the_bubbles_menu_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // Stand BUBBLE_MENU directly (the shape `open_bubble_menu` builds: rows, popup at (0, 44),
    // dpi 96) and put the fake handle in PIN_BUBBLE_HWND via BubblePutBack; no real window is
    // needed because `close_pin_bubble_menu` reads the slot and takes the menu.
    let _bubble = BubblePutBack::put(HWND(0x2000 as *mut _));
    let rows = bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false);
    let popup = bubble_menu_popup((0, 44), 400, 400, 96, &rows);
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = Some(BubbleMenu {
            rows,
            popup,
            hover: None,
            dpi: 96,
        });
    }
    assert!(bubble_menu_is_open(), "the bubble's menu is up");

    // Publish the hook ask: the take closes BUBBLE_MENU while the card menu flag stays clear.
    request_pin_menu_dismiss();
    assert!(
        take_pin_menu_dismiss(),
        "the ask is taken and a menu is the thing it closes"
    );
    assert!(!bubble_menu_is_open(), "the bubble's menu is away with it");
    assert!(!pin_menu_is_open(), "and the card's own was never up");
    assert!(pinned(), "while the pin that was standing is left standing");
}

/// Pressing the bubble menu's `Pause on Minimize` row toggles the kind's switch
/// (`toggle_pause_on_minimize`), rebuilds `BUBBLE_MENU.rows`, repaints, and keeps the panel up with
/// the new `MenuMark::Check` (`src/ui/preview_window/pin_bubble.rs::bubble_menu_press`). It is the
/// only active bubble-menu row answered in place; a rule also stays up but is a no-op.
#[test]
fn a_press_on_the_bubbles_pause_switch_turns_it_over() {
    let _room = the_room_to_itself();

    // Both pause switches on (`pin_pause_video`, `pin_pause_audio`) so the press turns one off. The
    // pin stands because `bubble_menu_press` rebuilds rows via `bubble_is_playing()` (reads
    // `pin_state()` + `pin.transport`).
    let _switches = PausePreviewSettings::stood_at(true, true);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // CURRENT_MEDIA = Audio: `bubble_pause_on_minimize(Audio)` = `Some(pin_pause_audio())` (the
    // sound's switch); kinds with no mapping get no `Pause on Minimize` row at all
    // (`src/ui/preview_window/pin_lifecycle.rs::pin_pause_audio`).
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(8, 4);
        media.media_type = MediaType::Audio;
        *slot = Some(media);
    }

    // Stand BUBBLE_MENU in PIN_BUBBLE_HWND as the dismiss test above does; `open_bubble_menu`
    // builds the same shape (rows, popup at (0, 44), dpi 96).
    let hwnd = HWND(0x2000 as *mut _);
    let _bubble = BubblePutBack::put(hwnd);
    let rows = bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false);
    let popup = bubble_menu_popup((0, 44), 400, 400, 96, &rows);
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = Some(BubbleMenu {
            rows,
            popup,
            hover: None,
            dpi: 96,
        });
    }

    // Row index resolved by label (`row_at` on rebuilt `bubble_menu_chrome_rows`); point from the
    // stored popup's laid-out band via `bubble_row_point`.
    let index = row_at(
        &bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false),
        "Pause on Minimize",
    );
    let (x, y) = bubble_row_point(index);
    assert!(
        unsafe { bubble_menu_press(hwnd, x, y) },
        "a hand on the switch is the menu's own"
    );

    assert!(
        !CONFIG.lock().expect("the configuration").pin_pause_audio,
        "the sound's switch was on, so the press turned it off"
    );
    let check = {
        let menu = BUBBLE_MENU.lock().expect("the bubble's menu");
        let menu = menu.as_ref().expect("the panel stays up over the switch");
        matches!(menu.rows[index].mark, pin_chrome::MenuMark::Check(false))
    };
    assert!(
        check,
        "and the check the panel carries is the switch it now stands for"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// A minimize pick (`Minimize to Bubble`/`Minimize to Taskbar`) writes `config.pin_minimize_to`
/// (`set_pin_minimize_to`, same field as the tray's `Pin Mode → Minimize`) and closes the panel:
/// the pair is one radio group answered via `shared_menu_row_press` (`MinimizeTo*` arms return
/// `false`), not a toggle that stays up.
#[test]
fn a_press_on_the_bubbles_minimize_pick_writes_the_setting() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _target = PinMinimizeToPutBack::put(PinMinimizeTo::Bubble);
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // CURRENT_MEDIA = Audio: the bubble rows are built for Some(MediaType::Audio).
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(8, 4);
        media.media_type = MediaType::Audio;
        *slot = Some(media);
    }

    // Same manual BUBBLE_MENU + PIN_BUBBLE_HWND stand-up as the pause-switch test above.
    let hwnd = HWND(0x2000 as *mut _);
    let _bubble = BubblePutBack::put(hwnd);
    let rows = bubble_menu_chrome_rows(Some(MediaType::Audio), true, false, true, false, false);
    let index = row_at(&rows, "Minimize to Taskbar");
    let popup = bubble_menu_popup((0, 44), 400, 400, 96, &rows);
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = Some(BubbleMenu {
            rows,
            popup,
            hover: None,
            dpi: 96,
        });
    }

    let (x, y) = bubble_row_point(index);
    assert!(
        unsafe { bubble_menu_press(hwnd, x, y) },
        "a hand on a minimize pick is the menu's own"
    );
    assert_eq!(
        CONFIG.lock().expect("the configuration").pin_minimize_to,
        PinMinimizeTo::Taskbar,
        "the pick wrote the place the tray's own row writes"
    );
    assert!(
        !bubble_menu_is_open(),
        "and the panel goes away with the pick, the way a menu a choice was made in does"
    );

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
}

/// `close_pin_menu` from the pin window's side closes both panels and leaves the pin standing: same
/// teardown as the captured outside press in `window_proc` (WM_LBUTTONDOWN/WM_RBUTTONDOWN off the
/// rows), not the hook's ask a tick later; returns whether a menu was open.
#[test]
fn closing_the_menu_from_the_window_side_puts_both_panels_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { open_pin_menu(hwnd, 20, 20, PinMenuPage::Chrome) };
    assert!(pin_menu_is_open(), "the menu is up");
    assert!(pinned_menu_geometry().is_some(), "both panels are painted");

    assert!(
        unsafe { close_pin_menu(hwnd) },
        "closing an open menu says it came down"
    );
    assert!(!pin_menu_is_open(), "and the menu is away");
    assert!(pinned_menu_geometry().is_none(), "both panels with it");
    assert!(pinned(), "while the pin that was standing is left standing");

    assert!(
        !unsafe { close_pin_menu(hwnd) },
        "closing a menu that is down says there was nothing to put away"
    );
}

/// `pin_menu_point_is_outside` is true on neither panel's rows and false on a row: `window_proc`
/// uses it to tell a captured press on another app/taskbar (close the menu, swallow the press) from
/// one on a row. Input is screen px; the test is `menu_row_at` over both panels, not panel rects.
#[test]
fn a_point_off_both_panels_is_outside_and_one_on_a_row_is_not() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 120, 120, PinMenuPage::Chrome) };
    let paint = pinned_menu_geometry().expect("the menu is up");

    // Shuffle is a real row on the sound-card menu: not outside.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Shuffle"));
    assert!(
        !pin_menu_point_is_outside(x, y),
        "a press on a row of the menu is on the menu"
    );

    // 10 px left of the panel at first-row height: outside both panels' rows.
    let x = paint.popup.panel.left - 10;
    let y = paint.popup.rows_top + paint.popup.row_height / 2;
    assert!(
        pin_menu_point_is_outside(x, y),
        "a press off the panel is outside"
    );

    // Far off the menu (-1000, -1000): outside, like a press on another window.
    assert!(
        pin_menu_point_is_outside(-1_000, -1_000),
        "a press from another window is outside"
    );
}

/// Register `PIN_MENU_CLASS` once per test process with the same WNDCLASSEXW fields the app
/// registers at preview-loop start (`src/ui/preview_window/event_loop.rs::run_preview_window`:
/// `CS_HREDRAW | CS_VREDRAW`, `pin_menu_proc`, `IDC_ARROW`). Only `a_standing_menu` needs it:
/// `render_pin_menu` creates the real menu window once `PREVIEW_HWND` is a test stand-in.
fn register_the_menu_window_class() {
    static REGISTERED: std::sync::Once = std::sync::Once::new();
    REGISTERED.call_once(|| {
        // Safety: class name, hInstance and wndproc are this process's own; `Once` registers once,
        // and the class outlives every window the tests create from it.
        unsafe {
            let hinstance = GetModuleHandleW(None).expect("the module's own handle");
            let class = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                style: CS_HREDRAW | CS_VREDRAW,
                lpfnWndProc: Some(pin_menu_proc),
                hInstance: hinstance.into(),
                hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
                lpszClassName: PIN_MENU_CLASS,
                ..Default::default()
            };
            RegisterClassExW(&class);
        }
    });
}

/// Guard for a menu standing in the app's real menu window (`PIN_MENU_HWND`) over a card stand-in
/// (`PREVIEW_HWND` slot), restoring both slots and pointer capture on drop. The card's window is
/// only a stand-in: the menu window is its sibling, and `open_pin_menu` takes capture on the card
/// and paints both (`src/ui/preview_window/pin_menu_window.rs`).
struct AStandingMenu {
    menu: HWND,
    stand_in: HWND,
    preview: isize,
}

/// Stand the pin's own menu up the way a right-click does (`open_pin_menu` on the card stand-in)
/// with the menu window left layered at 1/255 alpha, ready for `WindowFromPoint`.
fn a_standing_menu() -> AStandingMenu {
    register_the_menu_window_class();

    // Safety: this test's own window via `a_window_of_the_suite_kept_back` (hidden, layered alpha
    // 0, NOACTIVATE, in the room's ledger); it stands in for the card's window and is never shown
    // on the user's desktop. The menu's roads only need its box as capture/playlist-naming target.
    let stand_in = unsafe {
        a_window_of_the_suite_kept_back(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            w!("STATIC"),
            WS_POPUP,
            (40, 40, 240, 160),
        )
    };
    let preview = PREVIEW_HWND.swap(stand_in.0 as isize, Ordering::SeqCst);
    // Guard built before the calls that can panic, so `Drop` restores PIN_MENU_HWND, PREVIEW_HWND
    // and releases capture even on a failed assertion (`AStandingMenu`).
    let mut menu = AStandingMenu {
        menu: HWND::default(),
        stand_in,
        preview,
    };

    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    // Safety: `open_pin_menu` takes capture on the card stand-in and paints both windows; it is the
    // same road `window_proc`'s right-click arm runs (`PinRightClickAnswer::Menu` -> `open_pin_menu`).
    unsafe { open_pin_menu(stand_in, 300, 300, PinMenuPage::Chrome) };
    menu.menu = HWND(PIN_MENU_HWND.load(Ordering::SeqCst) as *mut _);

    // The menu window is created by `render_pin_menu` -> `pin_menu_window` (app's own, no
    // WS_EX_TRANSPARENT) and shown topmost by `open_pin_menu`; the test may only change its alpha so
    // the panel draws nothing on the user's screen while hit-testing unchanged.
    // GOTCHA: alpha must be 1/255, not 0: a layered window at alpha 0 is skipped by the hit test and
    // `WindowFromPoint` answers with the window behind the panel (the very fault this test covers).
    // Alpha 1 is still composited, not absent (same step as `pin_film_thumbnail::INVISIBLE_ALPHA`).
    // A window's alpha is its own (not inherited from the layered card stand-in): the menu is a
    // sibling of it.
    unsafe { SetLayeredWindowAttributes(menu.menu, COLORREF(0), 1, LWA_ALPHA) }
        .expect("the menu's own window, at no alpha");

    menu
}

impl Drop for AStandingMenu {
    fn drop(&mut self) {
        // Safety: all handles are this test's own; releases the capture `open_pin_menu` took on the
        // stand-in, destroys the menu window, puts the stand-in away through the ledger, and
        // restores the process-wide slots `PIN_MENU_HWND` (0) and `PREVIEW_HWND` (saved).
        unsafe {
            hide_pin_menu_window();
            let _ = ReleaseCapture();
            if !self.menu.is_invalid() {
                let _ = DestroyWindow(self.menu);
            }
            // Put the stand-in away through the ledger: `put_away_a_window_of_the_suite` destroys it
            // and removes it from `THE_WINDOWS_OF_THE_SUITE`, which the room's tripwire reads.
            put_away_a_window_of_the_suite(self.stand_in);
        }
        PIN_MENU_HWND.store(0, Ordering::SeqCst);
        PREVIEW_HWND.store(self.preview, Ordering::SeqCst);
    }
}

/// Regression: a press on a row of the pin's own menu hits the menu window, not the listing under
/// it (`WindowFromPoint` at the row's point == `PIN_MENU_HWND`).
/// WHY: the menu window is created without `WS_EX_TRANSPARENT`
/// (`src/ui/preview_window/pin_menu_window.rs`): the Explorer hook reads the window under the
/// pointer (`PointerTick::of` -> `the_window_under_the_point`), and a click-through menu would
/// answer with the listing behind it, so pressing `Minimize to Bubble` would put the pin away and
/// re-hover the file behind that row (`pin_lifecycle::bring_a_put_away_pin_back`).
#[test]
fn the_hand_on_a_row_of_the_menu_is_on_the_menu() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let _config = ConfigFilePutBack::take();
    let menu = a_standing_menu();

    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Minimize to Bubble"));

    // Safety: `WindowFromPoint` only queries the desktop's z-order at a screen point; no handles
    // are dereferenced (same query the Explorer hook makes via `PointerTick::of`).
    let under = unsafe { WindowFromPoint(POINT { x, y }) };
    assert_eq!(
        under, menu.menu,
        "the hand on ({x}, {y}) is on the menu's own window ({:#x}): a window the pointer passes \
         through answers with the listing behind it, which is a file the user never clicked",
        menu.menu.0 as isize
    );
}
