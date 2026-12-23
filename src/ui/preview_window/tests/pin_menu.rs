use super::*;
// The one question this file asks the desktop rather than the pin: what is under a point of the
// screen, which is how the Explorer hook reads a press.
use windows::Win32::UI::WindowsAndMessaging::{DestroyWindow, WindowFromPoint};

/// The three settings the card's menu holds, put where a test
/// asks and put back when the guard is dropped, so a test beside
/// this one is answered with the machine's own (the house
/// pattern: `SeekSettings` in `pin_audio_seek`).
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

/// The two settings the persistent `Info Panel`'s own menu page reads — whether it persists and
/// the hover verbosity it is in — put where a test asks and put back when the guard is dropped.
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

/// `Document → Pin Mode → Full Mode`, put where a test asks and put back when the guard is
/// dropped: whether a pinned document is handed whole to Chromium's viewer or stays the
/// one page this app draws itself (see `pdf_viewer::chromium_draws`).
struct FullModePutBack(bool, bool);

impl FullModePutBack {
    fn put(on: bool) -> Self {
        // Both layers, as `PdfFullMode` stands them: the setting and the standing pin's own
        // mode, which is the one a pin already up is asked by (see
        // `the_pinned_document_is_full`).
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

/// The app's own configuration file while a test has it: a folder of the test's own holding
/// it, taken away when the guard is dropped. A press on a menu's check row writes the
/// configuration the way every setting this app's own menus write is, and the machine's own
/// file is the one a run of the app watches every second and takes what it finds in — so a
/// test that pressed a row over the machine's own would change what that run had
/// (`ConfigFolderOfItsOwn`). The file is one file, so the guard holds the turn to have it
/// until the test is done.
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

/// The media slot stood at a kind for the length of a test and put back when the guard is
/// dropped. A pinned window's menu holds the rows its kind has — the hold and the switch are
/// a film's or a sound's — and the kind is read off the slot rather than off the pin (see
/// `bubble_menu_rows`), so a test of them has to say which kind is on screen.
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

/// Whether a text preview is on screen, stood where a test asks and put back when the guard is
/// dropped: the one fact that tells a pinned page's own `Select All` / `Copy` menu from the
/// window's, and a fact the preview loop publishes rather than a test's to leave standing (see
/// `TEXT_PREVIEW_HOLDING`).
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

/// A pin stood up for a test and whatever was there before it put
/// back when the test is done — even when it is done by panicking —
/// because a test that leaves a pin up is a test every test after it
/// is standing inside (see `stand_pin`).
struct PutBack(Option<PinnedPreview>);
impl Drop for PutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// A process declared a window of its own for the length of a test, putting the flip back when
/// the guard is dropped, including when a body panics.
struct DetachedForTheTest;

impl Drop for DetachedForTheTest {
    fn drop(&mut self) {
        crate::app::detach::forget_this_window_is_its_own();
    }
}

/// The bubble a collapsed pin leaves, put up where a test asks and taken away again when the
/// guard is dropped: its handle and the menu it holds are slots for the whole process, and a
/// test that leaves either filled is a test every test after it stands inside (see
/// `PIN_BUBBLE_HWND` and `BUBBLE_MENU`).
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

/// A pin showing a picture this app draws itself, big enough that a right-click on it leaves the
/// whole of its menu's room on the screen beside it — the kind that shares its menu with a
/// bubble, which a sound's card does not (see `pin_shows_an_audio_card`).
fn a_picture_whose_menu_fits_the_screen() -> PinnedPreview {
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 500, 420);
    pin
}

/// A pin stood up for a test showing a sound's card big enough that a right-click on it
/// leaves the whole of the menu's room on the screen beside it: the panel is placed against
/// the display's own work area rather than against the card's box, so the card is no longer
/// asked to be tall enough to hold its own menu — and these tests keep a card that would
/// have been, which is the shape a card on a real machine has (see
/// `pin_chrome::menu_popup_from_point`).
fn a_sound_card_whose_menu_fits_the_screen() -> PinnedPreview {
    PinnedPreview {
        content: (100, 100, 500, 420),
        ..sound_pin()
    }
}

/// The rows the menu holds are the settings it is the face of, and what
/// the pin does with them: the band the card can grow under itself and
/// its rule, the two ways out of the pin,
/// the rule, the playback of the file in it, the rule again,
/// and then the settings — the two doors, neither carrying
/// a mark and both carrying the arrow a door carries — with the shuffle
/// between them carrying the check it is the face of, the end-of-file
/// flyout is the three ends with the one the pin plays by carrying its disc,
/// and the seek flyout is the four choices, in the order the tray
/// lists them in, with the one the pin plays by carrying its disc.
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

    // A configuration that names the defaults is a menu that
    // marks the defaults: a loop at the end of a file, the walk in
    // the folder's own order, and the
    // beginning the way a pinned sound starts.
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

/// The hold row is named for what it will do rather than for what the row already does,
/// the way the bubble's own hold is: `Pause` while the sound behind the card is playing
/// and `Play` while it is held — the same answer the card's own play button gives, and
/// the row holds its place in the menu whichever of the two it says (see `menu_rows` and
/// `a_sound_is_playing`).
///
/// The media slot is the one place the answer is read from, so it is taken for the length
/// of the test and put back what it was: a player of this app's is the process in it, and
/// a test notes one rather than beginning one (see `PlayerProcess::Noted`).
#[test]
fn the_hold_row_is_named_for_what_it_will_do() {
    let _room = the_room_to_itself();

    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    // Nothing behind the card: the row offers to set the sound going.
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

    // A player of this app's behind the sound: the row offers to hold it, in the same
    // place it sat before — only what it says moves.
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

/// A right-click on an audio pin opens the card's menu at the point it
/// landed — with no panel before the press and the panel there the moment
/// it has landed, which is no animation — and a second right-click while
/// the panel is up moves it to the new point rather than putting it away.
/// A point near the window's own corner is held inside the window.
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

    // A point that leaves the panel room: the panel's own top-left is the
    // point itself, the moment the press has landed.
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

    // It opens on its main page: the ways out of the pin, the rule, the playback, the rule
    // again, and the Shuffle check between the two doors.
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

    // A second right-click moves the panel to the new point, and the menu
    // stays up.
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

    // A right-click near the far corner of the screen would put the panel off
    // it, so the placement holds it inside: the room a panel is held in is the
    // display's own work area and not the card's box, which is what lets a menu
    // taller than the card keep every one of its rows (see `pin_menu_window`).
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

/// A right-click on a pin that is not showing a sound's card opens the window's own menu from its
/// title bar: the same rows a bubble's menu holds, settings and all, and no panel beside it,
/// because nothing on it is a setting a flyout hangs off (see `bubble_menu_rows` and
/// `pinned_menu_paint`).
#[test]
fn a_right_click_on_a_pin_that_is_not_a_sound_opens_the_window_menu() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    // A framed card is not a sound's own card: the two menus are told apart by the
    // pin's own three facts rather than by the media's kind (see `pin_shows_an_audio_card`).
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

/// A right-click on the caption's written line — its name or the facts after it — holds the
/// three copy commands above the window's rows, with a rule between them and the rows the
/// window itself offers (see `PinMenuPage::CaptionText`).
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

/// An empty `Copy Details` has nothing to put on the clipboard and answers nothing, through the
/// one copy road the caption's row and the persistent Info Panel's menu command share.
#[test]
fn copy_details_with_nothing_to_say_answers_nothing() {
    assert!(!unsafe { copy_details_text(HWND(0x1000 as *mut _), "") });
}

/// A right-click on the persistent `Info Panel` opens the pin's own themed menu on its page:
/// `Copy Details` stands above a rule and the pin's own rows, offered when the panel has facts
/// to copy, drawn and answered by the same menu the pin window's own right-clicks use.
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

/// `Copy Path` writes the path the way Explorer's own `Copy as path` does: the Shell's verbatim
/// prefix off and the path in double quotes, so a pasted name holding spaces stays one name.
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

/// A point on the facts after the name is the caption's detail run, and the copy rows it opens
/// keep `Copy Details` offered because there is a run to copy (see `pin_chrome::CaptionTextLayout`).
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

/// The caption's text tooltip says the whole line the strip had to leave off: the name's tooltip
/// names the file and then its facts, while the facts' own tooltip says the facts alone. A
/// caption narrowed past even its name draws no run, and its empty title room answers the pointer
/// with the whole line (see `caption_tooltip_text` and `CaptionTextLayout::tooltip_part_at`).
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

/// And a right-click out on the media opens the same panel without the rows that write a setting:
/// the actions on the file and the ways out, which is the menu a picture's own body is answered
/// with (see `PinMenuPage::Body`).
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

/// A standing window's menu opens on the walk, with the maximize its caption carries under the
/// rule and named for what it will do: `Maximize` on a window at its own box and `Restore` on one
/// that is maximized. The hold is glued under the maximize where the kind behind it plays — while a
/// bubble's own menu opens on the hold, a collapsed pin having no window to maximize (see
/// `bubble_menu_rows`).
#[test]
fn a_standing_menu_opens_on_the_walk_and_the_maximize_under_it() {
    let _room = the_room_to_itself();

    // A film still standing: the walk, the maximize, and the hold glued under it.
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

    // A kind with nothing to hold: the maximize alone under the walk's rule.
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

    // And what that row says about a window that is already maximized — the way back, which is the
    // caption's own button's ask all the same.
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

/// A standing document pin's menu opens on the document's mode — named for the other one, over
/// a rule — from its chrome and from its frame alike, and a press on it asks for the pin to be
/// taken up again on its file through a hover in the other mode, **for that pin alone**: the
/// setting it started from is left standing either way (see `BubbleMenuRow::FullMode` and
/// `pin_bubble::switch_document_mode`).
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

    // The setting's own file, seeded at on in this test's own folder: a press or a take-up
    // that went through the road the tray's `Document → Pin Mode → Full Mode` takes
    // (`commit_config`) would rewrite it, bump the configuration generation and publish
    // `ConfigChanged` — so the file's bytes, the tray's snapshot, the generation and the
    // preview channel are all read around every press and take-up below, and none may move.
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

    // From the chrome: `Preview Mode` over a rule, and the press asks for the page — with the
    // setting itself left standing at on.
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

    // The take-up that ask makes, as the loop makes it: the mode the ask carries is noted
    // and the take-up beginning consumes it into the pin's own mode (see
    // `begin_a_take_up`), leaving the setting where it stood. It is the pin the frame's
    // press below is made on.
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

    // From the frame: the media's page carries the row too, though it holds no other setting,
    // and now names the viewer a press switches back to.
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

    // That take-up, as the loop makes it: noted, begun, and begun in the mode the ask
    // carried — with the setting, its file, its generation and its snapshot where the
    // press found them (see `begin_a_take_up`).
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

/// The same press with the setting off, on a document pin and on every other kind that
/// carries the row: a pin standing as the page names **Full Mode** on its chrome and its
/// frame alike, and a press asks for the pin to come back whole — for that pin alone, with
/// the setting still off in the configuration, the tray's snapshot, the file on disk and
/// the generation. The take-up that ask makes stands the pin whole however the setting
/// stands, and a take-up with no ask noted stands it as the page the setting says.
///
/// The row is the kind's rather than the file's (see `bubble_menu_rows`), so the kinds are
/// stood here one by one — a page, an Office document, a render-engine document and a
/// book — while the extensions behind them (`docx`, `pptx`, `xlsx` the among them) are the
/// matrix in `engines::pdf_viewer`'s own tests.
#[test]
fn a_press_on_the_mode_row_turns_a_pin_whole_with_the_setting_off() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _full = FullModePutBack::put(false);
    let _kind = MediaKindPutBack::put(MediaType::Pdf);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    let path = pinned_path().expect("the pin is standing on a file");

    // The setting's own file, seeded at off in this test's own folder: read around every
    // press and take-up below, and none of it may move (see the test above).
    let config_file = crate::config::config::AppConfig::config_path()
        .expect("the test's own config folder names a file");
    {
        let config = CONFIG.lock().expect("the configuration");
        config.save();
    }
    let config_on_disk = std::fs::read(&config_file).expect("the seeded configuration was written");
    let assert_setting_off_untouched = |place: &str| {
        // Read and let go before anything is asserted, as `full_mode` above does: an
        // assertion that failed with the lock in hand would poison it for every test after.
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

    // A press on the mode row of the page named, with the generation and the preview
    // channel read around it: the menu's own, and no `ConfigChanged` published for it.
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

    // Every other kind that carries the row, from the frame: an Office document (Microsoft
    // Office's among them, which no viewer will ever take — the flag and the row are still
    // the pin's to turn over), a render-engine document and a book.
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

    // The take-up that ask makes, as the loop makes it: noted, begun, and begun whole with
    // the setting where it stood — and a second take-up with no ask noted, over the pin
    // still standing, keeps the mode that take-up began in (a swap's install queues exactly
    // such a second take-up, see `begin_a_take_up`); only once the pin is down does a
    // take-up with no ask noted begin as the page again, which is the setting's own mode
    // where no pin stands and no repin asked for one.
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

/// A detached window's own menu carries the same document mode row live: its own process repins
/// its pin on the same file and in the other mode, with the setting it started from and the
/// detached state itself left as they stand — no other window is asked to change.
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

/// A swap's install queues a second take-up for the file it has just installed onto the pin
/// that is up (`install_pinned_media`'s `PreviewMessage::Pin`), and that second take-up
/// begins with nothing noted: the repin's ask was taken by the take-up that began the swap
/// (see `begin_a_take_up`). The second take-up must therefore keep the mode the first began
/// in — however the setting stands — or a pin forced whole at the setting off comes back as
/// the page under the transparent media its load answered (the band's checkerboard), and one
/// forced back to the page at the setting on comes back whole under its raster. The pin
/// being stood here is what makes the second take-up a swap's rather than a new pin's: with
/// no pin standing, a take-up with nothing noted starts in the setting's mode, either way.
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

    // The setting alone, moved without the pin's fact: `FullModePutBack::put` stands both,
    // and it is the setting standing apart from the pin's mode that this test is about.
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

    // At the setting off: a forced-whole take-up, then the swap's second take-up over the
    // standing pin with nothing noted, which keeps the pin whole.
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

    // A pin whose own mode is the page — its own menu switched it back — keeps that page
    // across a take-up over the pin still standing with nothing noted.
    set_the_pins_document_full(false);
    begin_a_take_up();
    assert!(
        !the_pinned_document_is_full(),
        "and a standing pin whose own mode is the page keeps the page on its next take-up"
    );

    // Symmetrically at the setting on: a forced-page take-up, then the swap's second
    // take-up over the standing pin with nothing noted, which keeps the pin as the page.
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

    // With no pin standing there is no pin's own mode to keep: a take-up with nothing noted
    // starts in the setting's mode, at either standing of the setting — the fact left behind
    // by the pin that stood here (the page, above) is not carried into it.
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

/// Which page of its own menu a right-click asks a pinned window for: the window's rows on a
/// sound's card and on the title bar of a picture; the window's rows without the settings on the
/// body of a picture and on the media of a film; the page's own commands over the text of a
/// pinned page; and nothing at all on the transport bar of a film, which is the player's own
/// strip along the bottom (see `pin_right_click_page`).
#[test]
fn a_right_click_asks_for_the_page_its_row_of_the_window_holds() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _no_page = TextHoldingPutBack::put(false);

    // A sound's card is all of it: no caption above the card and no bar under it, so
    // every row of the window is the menu's.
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

    // A picture: the title bar above its media is the window's, with the settings on it, and the
    // picture under it is the window's to draw without them.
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

    // A film's transport bar, which is the strip along the bottom of its window: the bar's own,
    // with the picture above it the window's.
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

    // A page of text, with a text preview on screen: the text asks for the page's own page —
    // its two commands above the window's rows — and the title bar above it for the window's.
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

/// The `QoL` right-click navigation (`Pin Mode -> QoL`): a plain right-click walks or
/// toggles the maximize in the media, `Ctrl`+right-click asks for the menu the press would
/// have had, and the chrome — a caption, a sound's whole card, a film's transport bar —
/// and a pinned page of text are never navigation's (see `pin_right_click_answer`).
#[test]
fn a_plain_right_click_navigates_only_where_the_press_is_not_the_chromes() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _no_page = TextHoldingPutBack::put(false);

    // The zones themselves: ninths of the width apiece, the middle everything between them.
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

    // A picture: the caption is the menu's whatever the switch says, and the media under it
    // navigates plain and asks plain with `Ctrl` held — and asks, as it always did, with the
    // switch off.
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

    // A film's transport bar: the seek bar's own press, prioritized over navigation — a
    // right-click there asks for nothing in either answer, as it did before the switch.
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

    // A sound's card: every row of it asks for the menu — its title rows, the card
    // between them and its command row (the seek bar and the buttons on it) alike —
    // and so does a row below the command row, where the playlist band stands when
    // it is open (its rows are named for the menu by the press, see `open_pin_menu`).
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

    // A page of text: the text is the menu's plain — the page's own rows, as an
    // editor's right-click is — in every zone, and asks for the same with
    // `Ctrl` held. The walk is the chevrons' and the arrows' (where the caret
    // does not hold them), never a right-click in the page.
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

    // An archive's listing pinned is that same page: worked in as text, its right-click
    // asks for the page's own menu in every zone, under either archive kind, and the
    // menu page a panel opened on it keeps over those kinds (see `PinMenuPage::over`).
    // (The holding fact is stood as the tick publishes it for a page with state.)
    let _archive = MediaKindPutBack::put(MediaType::Archive);
    let archive_pin = PinnedPreview::for_test();
    let caption = archive_pin.caption;
    stand_pin(Some(archive_pin));
    assert_eq!(
        pin_right_click_answer(10, caption + 5, 400, false, true),
        Some(PinRightClickAnswer::Menu(PinMenuPage::Text)),
        "a plain right-click in a pinned archive's listing is the page's menu, not a walk"
    );

    // A document handed whole to the PDF viewer: the band is the menu's in every zone,
    // because the document is worked in there — and the same file as the one page this
    // app draws itself (Full Mode off) navigates as a picture does. A Microsoft Office
    // page never resolves to a viewer file, so it navigates with Full Mode on too: it is
    // literally just an image.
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

/// **A model's band is the engine's, and its caption the window's**: f3d holds every press on the
/// picture — its own menu on a right press and its own pan on a middle one — so the window's menu is
/// the strip above it and nothing else (see `pin_band_is_the_models`).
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

    // And a kind that is not a scene is no band of the engine's at all: its right press is the
    // window's own menu and its middle one the window's own nothing.
    let _picture = MediaKindPutBack::put(MediaType::StaticImage);
    assert!(
        !pin_band_is_the_models(caption + 40),
        "a picture is not a scene"
    );
}

/// A right-click in the text of a pinned page opens the window's own menu with the page's own
/// commands above the rows the pin shares with a bubble, in the same panel and the same design
/// (see `PinMenuPage` and `bubble_menu_rows`).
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

/// A page's own commands belong to the page that was under the right-click rather than to the
/// panel: a walk that takes the pin from a page of text to a picture leaves the panel standing
/// over a file whose `Select All` and `Copy` are not there to be answered, so the panel holds the
/// rows every kind holds and a press on the first of them is that row's (see `PinMenuPage::over`).
#[test]
fn a_walk_off_the_page_leaves_the_panel_the_windows_own_rows() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    // A picture under a panel a right-click in the text of a page opened.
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

    // And a press where the page's `Select All` stood is the row drawn there now.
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

/// A key that reaches a pinned window puts the card's menu away before it is answered: the panel
/// is drawn over the card, and a hand that has gone back to the keyboard has left it. Escape — a
/// close everywhere else — is the menu's while it is up, as it is the bubble's own, so it puts the
/// panel away rather than the pin under it (see `close_pin_menu` and `pin_bubble`).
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

    // An arrow with the panel up is the walk it always was, and the panel goes with it.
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

    // Escape is the menu's while it is up: the panel goes, and the close it is everywhere else is
    // left for the next Escape there is no menu to answer.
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

/// A held modifier key does not put the card's menu away: `Ctrl` is the chord the menu is asked
/// with where `Plain Right Click Navigates` is on, and while it is held Windows repeats its
/// key-down. Those repeats are the chord's own key rather than a hand that has gone back to the
/// keyboard, so the panel stands with the hand still on it (see `window_proc`).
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

    // The first press of a modifier and its auto-repeats alike: either is the key that opened the
    // menu being held, and neither is a key that has come to answer the menu.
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

/// A press on a row a pinned window's menu shares with the bubble's leaves the ask that row
/// leaves there: the two walks and the close the same; `To Bubble`, which only a pin still
/// standing has, putting this pin away into a bubble centred where the row was pressed; and
/// `To Taskbar` — the row the two menus walk differently — putting it away into the app's own
/// place in the taskbar from the window it is standing in (see `shared_menu_row_press` and
/// `PinCommand::MinimizeToAt`).
#[test]
fn a_press_on_a_row_a_pin_shares_with_a_bubble_leaves_its_ask() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));

    // What each row is for, as the ask it leaves behind with the loop.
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
        // The queue is emptied first, so what is read is the ask this press left.
        take_pin_command();
        let paint = pinned_menu_geometry().expect("the menu is up");
        let (x, y) = menu_row_point(&paint, row_at(&paint.rows, label));
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on the {label} row is the menu's own"
        );
        // The bubble a `To Bubble` press leaves stands on the place the hand pressed rather
        // than on the minimize button it would otherwise take the place of (see
        // `collapse_pin_to_at`).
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

/// A press on either of the two places a minimize can put a pin writes the setting the tray's
/// own `Pin Mode → Minimize` writes, for the pin that is up as much as for a bubble: the row is
/// the setting's face rather than an ask, so nothing is left with the loop and the menu goes
/// away with the pick (see `shared_menu_row_press`).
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

/// The switch a pinned window's menu shares with the bubble's is turned over where it is pressed
/// and the panel stays up with the mark it now carries — there is nothing to pick from and the
/// mark is the answer (see `shared_menu_row_press`). A film's menu holds the switch because a
/// film is a kind with playback for it to hold back.
#[test]
fn the_switch_a_pin_shares_with_a_bubble_stays_up_with_its_mark() {
    let _room = the_room_to_itself();

    let _switches = PausePreviewSettings::stood_at(true, false);
    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::Video);
    let mut film = a_picture_whose_menu_fits_the_screen();
    // A film held where it stands, so that the hold row says the same thing on every machine
    // (see `bubble_is_playing`).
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

/// A row of the panel that reaches across the window's own title bar is the row's: the panel is
/// over the chrome, so the press is answered the way the same row is answered lower down rather
/// than beginning the drag a title bar begins (see `pinned_press`).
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
        // A panel at the window's own top-left corner, which is where a right-click in the
        // title bar there would have put it: its first rows lie in the title bar itself.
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

/// A row of the panel that lies outside the pin's own window is the row's: the panel floats in a
/// window of its own over the screen, and a press on it arrives at the pin's window from a place
/// beyond the pin's box — which is not an edge of the pin to resize from, but a row of the menu
/// to answer (see `pinned_press` and `pin_resize_edge`).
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

/// The painted menu carries the Seek row's arrow with the flyout
/// down — the arrow is a property of the main menu's panel, the
/// one placement answering it whether the flyout is up or not —
/// and the flyout's own panel and rows are carried only while the
/// flyout is up: the paint carries no flyout at all until it is,
/// which is what keeps the row's door sign up without its room.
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

    // The arrow, carried while the flyout is down: not nothing,
    // the side the flyout opens on.
    assert_ne!(
        paint.popup.arrow,
        pin_chrome::MenuArrow::None,
        "the Seek row carries its arrow with the flyout down"
    );

    // The flyout's panel and rows are absent until the flyout
    // is up.
    assert!(
        paint.flyout.is_none(),
        "the flyout's panel is carried only while the flyout is up"
    );

    // And when the flyout is up, its rows are carried and the
    // arrow is the side its panel is on — the same arrow the
    // menu carried without it.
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

/// A press on the Jump row is the door its flyout comes through: the
/// flyout opens beside the menu, and the menu itself stays up, its
/// two rows still showing. A hand that has come to press rather than
/// wait for the hover does not have to.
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

    // The middle of the End of File row, named rather than numbered: the dialogue's door.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "End of File"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the End of File row is the menu's own"
    );

    // The menu is still up, on its rows, with the flyout up beside it and hung on
    // the row the press landed on.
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

/// A press on the `Shuffle` row turns the check it carries over, writes it down, and
/// leaves the panel up showing it: the row is a check toggle with no flyout of its own,
/// so it is the one row of this menu a press answers without putting the menu away — and
/// what the check now says is the row's own answer. The setting is written to `config.ini`
/// the way every setting this app's own menus write is, which is why the file the press
/// writes is put back what it was when the test is done.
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

    // The middle of the Shuffle row, the check between the two doors.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Shuffle"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the Shuffle row is the menu's own"
    );

    // The setting is the opposite of what it was, in the
    // configuration the press holds...
    assert!(
        CONFIG
            .lock()
            .expect("the configuration")
            .pin_mode_audio_shuffle,
        "the walk was in the folder's own order, so the press turned the shuffle on"
    );
    // ... and in the file the press wrote it down to, which
    // is what a read of the configuration from where it
    // lives answers, where there is a file to write to at
    // all.
    if crate::config::config::AppConfig::config_path().is_some() {
        assert!(
            crate::config::config::AppConfig::load().pin_mode_audio_shuffle,
            "the file the press wrote holds the setting turned over"
        );
    }

    // The rows show the setting as it now is: the check row is ticked.
    let rows = menu_rows(false);
    assert!(
        matches!(
            rows[row_at(&rows, "Shuffle")].mark,
            pin_chrome::MenuMark::Check(true)
        ),
        "the Shuffle row is ticked now"
    );

    // And the panel is still up, because the row answers where it stands rather
    // than opening anything: the mark it carries is the answer.
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the panel is left up by the press that answered it")
    };
    assert!(
        paint.flyout.is_none(),
        "and no flyout comes with it: the check row opens nothing"
    );
}

/// A menu standing with the whole screen to its right opens its flyout to the right of
/// it, and one asked for at the screen's own right edge opens it to the left: the room a
/// flyout is placed in is the display's own work area and not the card's box, so what
/// says which side it opens on is where the menu stands on the screen — which is also why
/// a card no wider than the menu still has a flyout to open (see `pinned_menu_paint`).
#[test]
fn the_flyout_opens_right_of_the_menu_unless_the_screens_right_edge_says_otherwise() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    let screen = work_area_at(0, 0);

    // With the screen open to the right of it, the flyout is placed right of the menu it
    // came from.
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

    // Asked for at the screen's own right edge, it flips to the menu's left — the standard
    // Windows behaviour — with the menu itself left where the click put it.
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

/// A press on one of the end-of-file flyout's choice rows makes that end of file the one
/// the pin plays by from then on, and the menu goes away with the answer — the same bargain
/// the seek flyout's rows make (see `the_flyout_s_rows_answer_presses`).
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

    // The middle of the flyout's `Jump` row, which is the end the pin is not
    // playing by: Loop is on, so the press chooses Jump. The row is named by what it
    // says, and the band it is aimed with is the one it was laid out in (see
    // `flyout_row_point`).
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

/// A press anywhere outside the panel puts it away: the panel
/// is over the card, and a hand that has come for what is
/// under it is a hand that has left the menu. The point is
/// one the panel does not hold.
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

    // A point left of the panel, in the row of its first row: not the
    // panel, and not a row of any of the menu's.
    let x = paint.popup.panel.left - 10;
    let y = paint.popup.rows_top + paint.popup.row_height / 2;
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand off the panel is still the menu's to answer"
    );
    assert!(pinned_menu_geometry().is_none(), "so the panel is put away");
}

/// The rows that do something rather than answer a question leave their ask with the
/// preview loop, and put the menu away with it: the two ways out say where the pin goes, the
/// close takes it down, and the three playback rows ask for the same the card's own buttons
/// and the arrow keys do (see `PinCommand`).
#[test]
fn the_rows_that_do_something_leave_their_ask_with_the_loop() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // What each row is for, as the ask it leaves behind with the loop.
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
        // The queue is emptied first, so what is read is the ask this press left.
        take_pin_command();
        let paint = pinned_menu_geometry().expect("the menu is up");
        let (x, y) = menu_row_point(&paint, row_at(&paint.rows, label));
        assert!(
            unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
            "a hand on the {label} row is the menu's own"
        );
        // The bubble a `To Bubble` press leaves stands where the row was pressed (see
        // `collapse_pin_to_at`).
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

/// A rule is not a row a hand answers, so a press on one is nothing at all: no ask is left
/// behind and the menu stays exactly where it is.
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
    // The first rule of the menu, between the ways out of the pin and the playback.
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

/// The Seek row opens its flyout beside the menu: the
/// flyout's panel is right of the main menu's own
/// right edge, a small gap off it, and top-aligned
/// with the Seek row, so the menu the flyout came
/// from stays wholly visible beside it — and the
/// flyout holds the four seek choices, in the order
/// the tray lists them in, with the one the pin
/// plays by carrying its disc.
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

    // The flyout is beside the main menu, not over it:
    // its panel starts a small gap right of the main
    // menu's own right edge — the gap a panel is held
    // off the panel beside it — and its top is
    // the Pin Mode Seek row's own top, the row the flyout is
    // hung from.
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

    // The main menu is still inside the screen and
    // uncovered, and the flyout is inside the screen,
    // which is what keeps it reachable: the room a
    // panel is held in is the display's own work area
    // and not the card's box, which is what lets a
    // menu taller than the card keep every row (see
    // `pinned_menu_paint`).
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

    // The flyout holds the four seek choices, in the
    // order the tray lists them in, with the one the
    // pin plays by carrying its disc.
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

/// The flyout's rows answer a press each as its own
/// choice: a press on any row of the flyout is that
/// row's own — the choice pressed is the one the pin
/// plays by from then on, and the menu goes away with
/// the answer — rather than a press outside the menu.
#[test]
fn the_flyout_s_rows_answer_presses() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Remember, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // The four choices, in the order the flyout lists
    // them in.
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

        // The middle of the flyout's own row, which is
        // the row the choice is the face of.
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

/// A choice made in the flyout is written down, and
/// the whole menu goes away with it — both panels,
/// because the flyout is the menu's own. The choice
/// is written to `config.ini` the way every setting
/// this app's own menus write is, which is why the
/// file the press writes is put back what it was when
/// the test is done.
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

    // The middle of the flyout's last row, which is
    // the Random choice.
    let x = (flyout.popup.panel.left + flyout.popup.panel.right) / 2;
    let y = flyout.popup.rows_top + 3 * flyout.popup.row_height + flyout.popup.row_height / 2;
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on a row of the flyout is the menu's own"
    );

    // The choice is the one the pin plays by from then
    // on, in the configuration the press holds...
    assert_eq!(
        CONFIG
            .lock()
            .expect("the configuration")
            .pin_mode_audio_seek,
        AudioSeek::Random,
        "the pin played from the start, so the press chose Random"
    );
    // ... and in the file the press wrote it down to,
    // which is what a read of the configuration from
    // where it lives answers, where there is a file to
    // write to at all.
    if crate::config::config::AppConfig::config_path().is_some() {
        assert_eq!(
            crate::config::config::AppConfig::load().pin_mode_audio_seek,
            AudioSeek::Random,
            "the file the press wrote holds the choice made"
        );
    }

    // And the whole menu is away — both panels, because
    // the flyout is the menu's own.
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

    // The middle of the flyout's last row, which is the Random choice.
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

/// A press on the Seek row is the door the flyout comes through: the
/// flyout opens beside the menu, and the menu itself stays up, its
/// two rows still showing. A hand that has come to press rather than
/// wait for the hover does not have to.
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

    // The middle of the Pin Mode Seek row, the last of the menu's own settings rows.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    assert!(
        unsafe { pinned_menu_press(HWND(0x1000 as *mut _), x, y) },
        "a hand on the Pin Mode Seek row is the menu's own"
    );

    // The menu is still up, on its own rows, with the flyout up
    // beside it.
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

/// The menu's three file rows are armed on the press and made on the release that follows it: the
/// press takes the menu away and leaves the pin standing, and the hand-off waits for the button to be
/// let go of, so the program, the Shell's list or Explorer's own folder window is not raised under a
/// mouse button that is still down — which is the click the window it raised would otherwise have been
/// given (see `pin_menu_hand_off_release`).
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

/// A press outside both panels puts the whole menu
/// away: the panels are over the card, and a hand that
/// has come for what is under them is a hand that has
/// left the menu — whether the press lands left of the
/// main menu, in the gap between the two panels, or
/// below the flyout.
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

    // Three points neither panel holds, in the row of
    // the menu's first row, in the gap between the two
    // panels, or below the flyout: a hand off both
    // panels has left the menu.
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

/// The screen point a point of these tests' sound card is: the card's own box begins at
/// (100, 100), so a right-click on it at a point of its own is a point on the screen the
/// way the window's procedure takes one (see `client_to_screen`). What a panel is read
/// back as is already on the screen, because that is where it is drawn — in a window of
/// its own over the screen rather than inside the card (`pin_menu_window`).
fn on_screen(point: (i32, i32)) -> (i32, i32) {
    (100 + point.0, 100 + point.1)
}

/// The middle of a row of the main menu, taken from the band the panel laid
/// the row out in rather than from arithmetic on the row height: a rule between two groups of
/// rows takes half of one, so the row under one is not a row's height further down (see
/// `pin_chrome::MenuRowBand`). It is a point on the screen, because that is where the
/// panel is drawn (see `pin_menu_window`).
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

/// Where a row of a menu sits in it, counted by what it says: the rows a hand counts are the
/// rows themselves, and the number one of them sits at moves the moment another is put above
/// it (see `pin_menu::PIN_MENU_ROWS`).
/// The row that hands the window to a process of its own is a road a pin has and a window of its own
/// has spent: it is still listed — it is where the road out of being a pin stood — and it is listed
/// faded, in the card's own menu and in the menu a bubble and a standing window share, alike (see
/// `pin_chrome::MenuRow::disabled` and `app::detach`).
#[test]
fn a_detached_window_lists_its_own_hand_off_faded() {
    // The rows only, and no pin: what is asked here is the words and the marks a menu is drawn with,
    // and the one row of them that a window of its own gives up (see `menu_rows`).
    //
    // A pin's own menu and the one a window of its own draws: the same rows in the same order, with
    // the hand-off the one row the second no longer offers.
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

    // And the same in the menu a bubble's or a standing window's right-click opens, which is the one
    // every kind that is not a sound is drawn with.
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

fn row_at(rows: &[pin_chrome::MenuRow], label: &str) -> usize {
    rows.iter()
        .position(|row| row.label == label)
        .unwrap_or_else(|| panic!("the menu holds the {label} row"))
}

/// The middle of a row of a flyout: what
/// a press or a hover on that row is aimed with. It is taken from the band the panel laid
/// the row out in rather than from arithmetic on the row height (see
/// `pin_chrome::MenuRowBand`), and it is a point on the screen with it.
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

/// The middle of a row of the bubble's own menu, taken from the band the panel laid the row out
/// in — the same answer `menu_row_point` gives for a pinned window's panel (see
/// `pin_chrome::MenuRowBand`).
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

/// Ask the chrome tick about a screen point, for the pin that is up,
/// answering whether anything changed.
fn tick(cursor: Option<(i32, i32)>, now: Instant) -> bool {
    pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            Some(refresh_pin_chrome(pin, now, cursor))
        })
        .unwrap_or(false)
}

/// Whether the pin that is up has its Pin Mode Seek flyout up.
fn flyout_is_up() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.pin_mode_seek))
        .unwrap_or(false)
}

/// Hovering the Seek row opens its flyout after a short delay, and not
/// before: the first tick starts the timer, the flyout waits while the
/// pointer has not rested long enough, and it opens on the tick that
/// finds the delay elapsed.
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

    // The first tick the pointer is on the Seek row starts the timer;
    // the flyout is not up yet, however many ticks pass before the
    // delay is reached.
    tick(Some(seek), t0);
    assert!(!flyout_is_up(), "the flyout waits for the hover delay");
    tick(Some(seek), t0 + Duration::from_millis(100));
    assert!(
        !flyout_is_up(),
        "the flyout is not up before the delay has elapsed"
    );

    // Once the pointer has rested there for the delay, it opens.
    assert!(
        tick(Some(seek), t0 + Duration::from_millis(200)),
        "the flyout opening is a change worth a repaint"
    );
    assert!(flyout_is_up(), "the flyout opens after the delay");
}

/// Leaving the Seek row before the delay has elapsed cancels the timer:
/// a hand crossing the row on its way somewhere else opens nothing, and
/// waiting there afterwards does not open it either.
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
    // The pointer leaves the row before the delay: the timer is cleared.
    tick(Some(end_of_file), t0 + Duration::from_millis(50));
    assert!(!flyout_is_up(), "it did not open before the delay");

    // And it never opens on this rest, however long it lasts.
    tick(Some(end_of_file), t0 + Duration::from_millis(400));
    assert!(
        !flyout_is_up(),
        "leaving the Seek row before the delay cancels the flyout"
    );
}

/// A flyout that is up stays up while the pointer is over the Seek row,
/// the gap between the panels, or the flyout itself, and goes when the
/// pointer hovers another main-menu row or leaves the menu entirely.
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

    // Open the flyout by resting on the Seek row past the delay.
    let paint = pinned_menu_geometry().expect("the menu is up");
    let seek = menu_row_point(&paint, row_at(&paint.rows, "Pin Mode Seek"));
    let t0 = Instant::now();
    tick(Some(seek), t0);
    tick(Some(seek), t0 + Duration::from_millis(200));
    assert!(flyout_is_up(), "the flyout opened");

    // Over the flyout itself: it stays.
    let paint = pinned_menu_geometry().expect("the menu is up");
    let flyout = paint.flyout.as_ref().expect("the flyout is up");
    let on_flyout = (
        (flyout.popup.panel.left + flyout.popup.panel.right) / 2,
        flyout.popup.rows_top + flyout.popup.row_height / 2,
    );
    tick(Some(on_flyout), t0 + Duration::from_millis(300));
    assert!(flyout_is_up(), "the flyout stays up under the pointer");

    // In the gap between the two panels, at the Seek row's own height:
    // it stays up across it.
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

    // On the End of File row: it hides.
    let end_of_file = menu_row_point(&paint, row_at(&paint.rows, "End of File"));
    assert!(
        tick(Some(end_of_file), t0 + Duration::from_millis(500)),
        "the flyout going is a change worth a repaint"
    );
    assert!(
        !flyout_is_up(),
        "the flyout hides when the pointer hovers another row"
    );

    // Opened again, then the pointer leaves the menu entirely: it hides.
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

/// The row under the pointer is the row the paint washes: the main
/// menu's own row where the pointer is on the main menu, and the
/// flyout's row where it is on the flyout.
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

    // And on the flyout: its own row is the one washed.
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

/// A press that landed on another window is closed from the hook side: the ask the
/// Explorer hook publishes is taken by the loop's own tick, which puts the whole menu
/// away — both panels — and leaves the pin standing. A tick with no such ask leaves a
/// menu that is up exactly where it is.
#[test]
fn the_loop_takes_a_foreign_press_ask_and_puts_the_menu_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // Any ask another test left behind is taken before this one asks its own.
    take_pin_menu_dismiss();

    // A menu that is up with its flyout beside it: both panels are what the ask puts away.
    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.pin_mode_seek = true;
    });
    assert!(pinned_menu_geometry().is_some(), "the menu is up");

    // A tick that no press reached leaves it where it is.
    assert!(
        !take_pin_menu_dismiss(),
        "with no ask there is nothing for the loop to close"
    );
    assert!(pinned_menu_geometry().is_some(), "so the menu stays up");

    // The hook's ask for a press on another window, taken on the loop's tick.
    request_pin_menu_dismiss();
    assert!(
        take_pin_menu_dismiss(),
        "the ask is taken and the menu is the thing it closes"
    );
    assert!(pinned_menu_geometry().is_none(), "both panels are away");
    assert!(pinned(), "and the pin that was standing is left standing");
}

/// The same ask puts the bubble's own menu away: with the pin's window hidden the bubble is
/// the pin's own window, so a press the hook read on the browser beneath it — or on the
/// desktop — landed outside the bubble as surely as it landed outside the card's, and the
/// bubble's window never saw it to answer it (see `bubble_window_is_at` and
/// `close_pin_bubble_menu`).
#[test]
fn the_same_ask_puts_the_bubbles_menu_away() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // The bubble's own menu up in the circle a collapsed pin left, with the bubble's handle
    // in the slot the loop's tick reads it from — a window nobody has to put on a screen
    // for a menu to be stood up in a slot (see `open_bubble_menu`).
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

    // The hook's ask for a press that landed on another window, taken on the loop's tick.
    request_pin_menu_dismiss();
    assert!(
        take_pin_menu_dismiss(),
        "the ask is taken and a menu is the thing it closes"
    );
    assert!(!bubble_menu_is_open(), "the bubble's menu is away with it");
    assert!(!pin_menu_is_open(), "and the card's own was never up");
    assert!(pinned(), "while the pin that was standing is left standing");
}

/// A press on the bubble's `Pause on Minimize` row turns the kind's own switch over and leaves
/// the panel up with the check it now carries: the one row of a bubble's menu that answers where
/// it stands, the way the card's own `Shuffle` row answers (see `bubble_menu_press`).
#[test]
fn a_press_on_the_bubbles_pause_switch_turns_it_over() {
    let _room = the_room_to_itself();

    // Both switches on, so the press below has one of them to turn off, and a pin whose card
    // the standing menu is read against.
    let _switches = PausePreviewSettings::stood_at(true, true);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // A sound behind the bubble: the switch the menu's row carries is the sound's own half of
    // the pair, and a kind with no playback has no row to press at all (see `pin_pause_audio`).
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(8, 4);
        media.media_type = MediaType::Audio;
        *slot = Some(media);
    }

    // The bubble's own menu up in the circle a collapsed pin left, stood in the slot the loop's
    // tick reads it from, the way the dismiss test above stands it (see `open_bubble_menu`).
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

    // The middle of the switch's own band, named by what the row says rather than by the number
    // it happens to sit at.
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

/// A press on one of the bubble's two minimize picks writes the setting the tray's own
/// `Pin Mode → Minimize` writes and puts the panel away with it: the two rows are one group
/// rather than two switches, so a press on one is a choice made and not a mark turned over (see
/// `shared_menu_row_press`).
#[test]
fn a_press_on_the_bubbles_minimize_pick_writes_the_setting() {
    let _room = the_room_to_itself();

    let _config_file = ConfigFilePutBack::take();
    let _put_back = PutBack(take_pin_for_a_test());
    let _target = PinMinimizeToPutBack::put(PinMinimizeTo::Bubble);
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    // A sound behind the bubble, which is the kind the bubble's rows are read from.
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(8, 4);
        media.media_type = MediaType::Audio;
        *slot = Some(media);
    }

    // The bubble's own menu up in the circle a collapsed pin left, the way the switch's own test
    // stands it (see `open_bubble_menu`).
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

/// Closing the menu from the window side puts both panels away and leaves
/// the pin standing: the answer a captured outside press gets, rather than
/// the hook's ask a tick later.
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

/// A point on neither of the card's menu's panels is outside it, and a point on
/// a row is not: what a captured press aimed at another app or the taskbar is
/// told apart by. The panels are drawn in a window of their own over the screen,
/// so the point is a place on the screen and what says it is on the menu is a
/// panel's own rows (see `pin_menu_point_is_outside`).
#[test]
fn a_point_off_both_panels_is_outside_and_one_on_a_row_is_not() {
    let _room = the_room_to_itself();

    let _settings = MenuSettings::put(AudioSeek::Start, PinEndOfFile::Loop, false);
    let _put_back = PutBack(take_pin_for_a_test());
    stand_pin(Some(a_sound_card_whose_menu_fits_the_screen()));

    unsafe { open_pin_menu(HWND(0x1000 as *mut _), 120, 120, PinMenuPage::Chrome) };
    let paint = pinned_menu_geometry().expect("the menu is up");

    // The middle of the Shuffle row, which is a row the menu holds.
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Shuffle"));
    assert!(
        !pin_menu_point_is_outside(x, y),
        "a press on a row of the menu is on the menu"
    );

    // A point beside the panel, in the row of its first row: not the panel, and not
    // a row of any of the menu's.
    let x = paint.popup.panel.left - 10;
    let y = paint.popup.rows_top + paint.popup.row_height / 2;
    assert!(
        pin_menu_point_is_outside(x, y),
        "a press off the panel is outside"
    );

    // And a press that landed on another window or on the desktop.
    assert!(
        pin_menu_point_is_outside(-1_000, -1_000),
        "a press from another window is outside"
    );
}

/// Register the class the card's menu window is made from, once for the run, with the styles the
/// app registers it with: the real registration is the preview loop's own, at its start (see
/// `run_preview_window`), and a menu standing in a window of its own is the only road here that
/// asks for one.
fn register_the_menu_window_class() {
    static REGISTERED: std::sync::Once = std::sync::Once::new();
    REGISTERED.call_once(|| {
        // Safety: a class of this process's own, registered once, with the window procedure the app
        // creates the card's menu window with.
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

/// The pin's own menu, standing in a window of its own over the desk, and the screen put back when
/// the guard is dropped.
///
/// The card's window is a stand-in for the pin's own — the menu window is its sibling, and
/// `open_pin_menu` takes the pointer on the card and paints both — because what is asked here is
/// about the menu's window rather than about the card's (see `pin_menu_window`).
struct AStandingMenu {
    menu: HWND,
    stand_in: HWND,
    preview: isize,
}

/// Put the pin's own menu up by the road a right-click puts it up with, ready to be asked about.
fn a_standing_menu() -> AStandingMenu {
    register_the_menu_window_class();

    // Safety: a window of this test's own, standing where a card's would — and composited as nothing,
    // because a card's window is the desktop's and the user is typing somewhere while this runs (see
    // `a_window_of_the_suite`). It is never shown here: what the menu's roads ask of it is its box.
    let stand_in = unsafe {
        a_window_of_the_suite_kept_back(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            w!("STATIC"),
            WS_POPUP,
            (40, 40, 240, 160),
        )
    };
    let preview = PREVIEW_HWND.swap(stand_in.0 as isize, Ordering::SeqCst);
    // Made before anything can panic, so that the two slots and the mouse are put back whichever
    // assertion fails (see `AStandingMenu`).
    let mut menu = AStandingMenu {
        menu: HWND::default(),
        stand_in,
        preview,
    };

    stand_pin(Some(a_picture_whose_menu_fits_the_screen()));
    // Safety: the card's stand-in is the window the press that opened the menu came to, and a
    // right-click on its caption is the window's own page.
    unsafe { open_pin_menu(stand_in, 300, 300, PinMenuPage::Chrome) };
    menu.menu = HWND(PIN_MENU_HWND.load(Ordering::SeqCst) as *mut _);

    // **The menu's own window is the app's, and it is put up over the desk by the road a right-click
    // takes** — so what is asked of it here is the one thing a test may ask of a window that is not
    // its own: that the pixels the app painted be composited at no alpha, which leaves the panel
    // exactly where it stands for `WindowFromPoint` and draws none of it on the user's screen (see
    // `a_window_of_the_suite`). A window's alpha is its own and is not inherited from a window beside
    // it, so the card's stand-in being layered is no part of this: the menu is a sibling of it.
    //
    // **One of 255 and not 0, measured**: a layered window at alpha 0 is skipped by the hit test, so
    // `WindowFromPoint` answers with whatever stands behind the panel — which is the very fault this
    // test is about, and it fails on it. One step of alpha is composited rather than absent (the same
    // step the Shell's thumbnail of a source is kept at, see `pin_film_thumbnail::INVISIBLE_ALPHA`),
    // so the panel is still the window under the hand and none of it reaches the user's eye.
    unsafe { SetLayeredWindowAttributes(menu.menu, COLORREF(0), 1, LWA_ALPHA) }
        .expect("the menu's own window, at no alpha");

    menu
}

impl Drop for AStandingMenu {
    fn drop(&mut self) {
        // Safety: the windows are this test's own, the pointer is let go of the card's stand-in, and
        // the two handles the app holds are put back the way they were found — the menu window's is
        // a slot for the whole process, and a test that left it filled is a test every test after it
        // stands inside (see `PIN_MENU_HWND`).
        unsafe {
            hide_pin_menu_window();
            let _ = ReleaseCapture();
            if !self.menu.is_invalid() {
                let _ = DestroyWindow(self.menu);
            }
            // The card's stand-in is a window of the suite's own, and it is put away down the road
            // that also takes it out of the count the room's tripwire reads (see
            // `put_away_a_window_of_the_suite`).
            put_away_a_window_of_the_suite(self.stand_in);
        }
        PIN_MENU_HWND.store(0, Ordering::SeqCst);
        PREVIEW_HWND.store(self.preview, Ordering::SeqCst);
    }
}

/// The hand on a row of the pin's own menu is on the menu, and not on the listing the panel floats
/// over.
///
/// The fault this is a regression test for: the menu window was created transparent to the mouse, so
/// a press on one of its rows was read as a press on whatever stood behind the panel. The Explorer
/// hook asks Windows which window is under the pointer to know what a press picked (see
/// `PointerTick::of`), and a window the pointer passes through answers with the listing underneath —
/// so a press on **Minimize to Bubble** put the pin away and then handed the file behind that row
/// to it, which brought the window back showing that file.
#[test]
fn the_hand_on_a_row_of_the_menu_is_on_the_menu() {
    let _room = the_room_to_itself();

    let _put_back = PutBack(take_pin_for_a_test());
    let _kind = MediaKindPutBack::put(MediaType::StaticImage);
    let _config = ConfigFilePutBack::take();
    let menu = a_standing_menu();

    let paint = pinned_menu_geometry().expect("the menu is up");
    let (x, y) = menu_row_point(&paint, row_at(&paint.rows, "Minimize to Bubble"));

    // Safety: one question of the desktop, which is what the hook asks while the menu is up.
    let under = unsafe { WindowFromPoint(POINT { x, y }) };
    assert_eq!(
        under, menu.menu,
        "the hand on ({x}, {y}) is on the menu's own window ({:#x}): a window the pointer passes \
         through answers with the listing behind it, which is a file the user never clicked",
        menu.menu.0 as isize
    );
}
