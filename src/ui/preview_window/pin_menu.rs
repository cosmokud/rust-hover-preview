//! The menu a pinned window opens from a right-click on it: the state of
//! it, the rows it holds, and what a press on one of them does.
//!
//! A sound's card holds a menu of its own — the two ways out of the pin,
//! the playback of the file in it, and the settings it plays by, two of them
//! behind flyouts — while every other kind holds the same rows a bubble's
//! menu holds, down to the three ways out a pin still standing in its own
//! window has (see `bubble_menu_rows`). Both are the window's own rather than the tray's, so
//! their rows are read out of the same settings the tray's own `Pin Mode`
//! submenus write, and their panels are drawn by `pin_chrome` rather than by
//! the menu the shell draws: a menu that floats over the media is a panel
//! a hand reads and then does something about, and it is drawn the way
//! this window draws its own panels (see `pin_chrome::menu`).

use super::*;

/// Whether a press landed inside the pin's own menu (the popup or its flyout).
///
/// Cleared on read by the Explorer hook's `pin_watch`, so a press that dismissed the menu
/// or picked a row on it does not lower the preview behind Explorer when over an Explorer window.
/// It lives in `app::seam` because the side that asks it is the other one, and this is the name it
/// is written and read by.
use crate::app::seam::PIN_MENU_PRESSED;

pub(crate) fn note_pin_menu_pressed() {
    PIN_MENU_PRESSED.store(true, Ordering::SeqCst);
}

pub(crate) fn take_pin_menu_pressed() -> bool {
    crate::app::seam::take_a_pin_flag(&PIN_MENU_PRESSED)
}

fn point_in_panel(panel: &RECT, x: i32, y: i32) -> bool {
    x >= panel.left && x < panel.right && y >= panel.top && y < panel.bottom
}

/// The state of the card's menu: whether its panel is up, and which row's flyout is
/// up beside it.
///
/// Both are the window's own rather than the configuration's, because
/// they are what the pointer is looking at right now: a panel up is up
/// until a press puts it away, and a flyout up is up until the press
/// that put it up puts it back or a choice in it is made (see
/// `pinned_menu_press`).
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct PinMenu {
    /// Whether the panel is up.
    pub(super) open: bool,
    /// Which page of the menu the panel holds: the chrome's own rows, those rows without the
    /// settings where the right-click landed on the media, or the two commands a pinned page of
    /// text stands above them. It is what the right-click asked for rather than what the panel
    /// holds — a walk off the page it was opened over leaves the panel up, and the page it holds
    /// is read against what is on screen (see `PinMenuPage::over`).
    pub(super) page: PinMenuPage,
    /// Whether the End of File row's flyout is up beside the menu, rather than the menu
    /// holding its rows alone. Only one flyout is ever up: opening one puts
    /// the other away (see `refresh_pin_menu`).
    pub(super) end_of_file: bool,
    /// Whether the Hover Seek row's flyout is up beside the menu.
    pub(super) hover_seek: bool,
    /// Whether the Pin Mode Seek row's flyout is up beside the menu.
    pub(super) pin_mode_seek: bool,
    /// The hand-off to another program a press on one of the menu's last two rows has armed,
    /// answered on the release rather than where it was pressed: the program or the Shell's
    /// list is a window that comes up under the hand, and one raised while the mouse button is
    /// still down is a window the release lands on instead of this one
    /// (see `pin_menu_hand_off_release`).
    pub(super) hand_off: Option<PinMenuHandOff>,
    /// Where the right-click that opened the panel landed, on the screen: the
    /// panel's top-left, held inside the display's own work area by the placement (see
    /// `pin_chrome::menu_popup_from_point`).
    pub(super) point: (i32, i32),
    /// The row of the main menu the pointer is over, for the wash the
    /// row under the hand is painted with, or nothing where the
    /// pointer is not on a row (see `refresh_pin_menu`).
    pub(super) hover_main: Option<usize>,
    /// The row of the flyout the pointer is over, for the same wash.
    pub(super) hover_flyout: Option<usize>,
    /// When the pointer came onto the End of File row, while the hover timer
    /// that opens the flyout is running: cleared the moment the
    /// pointer leaves the row, so that a hand only passing over it
    /// opens nothing (see `refresh_pin_menu`).
    pub(super) end_of_file_since: Option<Instant>,
    /// When the pointer came onto the Hover Seek row, while the hover timer
    /// that opens the flyout is running: cleared the moment the
    /// pointer leaves the row, so that a hand only passing over it
    /// opens nothing (see `refresh_pin_menu`).
    pub(super) hover_seek_since: Option<Instant>,
    /// When the pointer came onto the Pin Mode Seek row, while the hover timer
    /// that opens the flyout is running: cleared the moment the
    /// pointer leaves the row, so that a hand only passing over it
    /// opens nothing (see `refresh_pin_menu`).
    pub(super) pin_mode_seek_since: Option<Instant>,
}

/// Which of the menu's ways out to another program a press has armed: the hand-off the
/// release makes once the button is let go of (see `pin_menu_hand_off_release`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum PinMenuHandOff {
    /// Hand the file to whatever the system has filed against it.
    DefaultApp,
    /// Show the Shell's own list of programs.
    OpenWithList,
    /// Show the file in the folder it lives in, selected and scrolled into view — Explorer's own
    /// `Show in folder` — a press that raises a window under the hand like the two above it, and so
    /// waits for the release for the same reason (see `reveal_in_explorer`).
    OpenPath,
}

/// Which page a right-click asks a pinned window's own menu for: the rows its chrome holds, those
/// same rows without the settings among them where the hand is out on the media, or — over the
/// text of a pinned page or the persistent `Info Panel` — those rows under the surface's own
/// commands, so the text or the details can be copied without the window's menu being a page away.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) enum PinMenuPage {
    /// The window's own rows, settings and all, which is what a right-click on the title bar asks
    /// for.
    #[default]
    Chrome,
    /// A right-click on the caption's written line — its name or the facts after it — which holds
    /// the three copy commands above the window's own rows (see `caption_copy_menu_rows`).
    CaptionText,
    /// The window's own rows out on the media, where the file is what the hand is on rather than
    /// the window the settings belong to: the playback, the walk and the ways out, with nothing
    /// in the panel that writes a setting.
    Body,
    /// A pinned page's text, whose own `Select All` and `Copy` stand above the window's rows.
    Text,
    /// The persistent `Info Panel` beside the pin, whose own `Copy Details` stands above the
    /// window's rows (see `info_panel_menu_rows`).
    InfoPanel,
}

impl PinMenuPage {
    /// The page of the menu a panel holds over `kind` of media: the one a right-click asked for,
    /// where what is under it is still that page's own kind. A walk that takes the pin from a page
    /// of text to another file leaves the panel up with the page's commands gone from under it —
    /// a `Select All` over nothing to select — so the page is read against what is on screen
    /// rather than written back on the walk, and a panel opened on the media stays the media's own
    /// rows wherever the walk lands (see `pinned_menu_paint` and `shared_menu_press`).
    fn over(self, kind: Option<MediaType>) -> Self {
        match (self, kind) {
            (PinMenuPage::Text, Some(MediaType::Text | MediaType::Archive | MediaType::Peazip)) => {
                PinMenuPage::Text
            }
            (PinMenuPage::CaptionText, _) => PinMenuPage::CaptionText,
            (PinMenuPage::InfoPanel, _) => PinMenuPage::InfoPanel,
            (PinMenuPage::Chrome, _) => PinMenuPage::Chrome,
            _ => PinMenuPage::Body,
        }
    }

    /// Whether the page holds the rows that write a setting, which only the panel opened from the
    /// window's chrome does (see `bubble_menu_rows`).
    fn settings(self) -> bool {
        matches!(
            self,
            PinMenuPage::Chrome | PinMenuPage::CaptionText | PinMenuPage::InfoPanel
        )
    }

    /// How many of the panel's rows are the page's own, above the rows the pin shares with the
    /// bubble.
    fn own_rows(self) -> usize {
        match self {
            PinMenuPage::Chrome | PinMenuPage::Body => 0,
            PinMenuPage::CaptionText => CAPTION_COPY_ROWS.len(),
            PinMenuPage::Text => TEXT_MENU_ROWS.len(),
            PinMenuPage::InfoPanel => INFO_PANEL_MENU_ROWS.len(),
        }
    }
}

/// What a repaint draws the card's menu from: the
/// panel it floats in, the rows in it, and the
/// Seek row's flyout beside it when the flyout is
/// up.
///
/// A value rather than a reference, for the reason every other thing a
/// repaint draws from is: the pin's lock is let go of before anything
/// is drawn (see `PinnedPaint`).
pub(super) struct PinMenuPaint {
    pub(super) popup: pin_chrome::MenuPopup,
    pub(super) rows: Vec<pin_chrome::MenuRow>,
    /// The row of the main menu the pointer is over, for the
    /// wash the row under the hand is painted with.
    pub(super) hover: Option<usize>,
    /// The Seek row's flyout, when it is up: its panel
    /// beside the main menu's, top-aligned with the
    /// Seek row, and the rows in it. The main menu's
    /// panel is `popup` as the flyout's own placement
    /// leaves it — on one side of the point the right-click
    /// landed or the other (see `pin_chrome::menu_flyout_from_menu`).
    pub(super) flyout: Option<PinMenuFlyout>,
    /// The scale the panels were laid out at, which is the scale they are painted at: the
    /// card's own, so that a panel's pads, rows and marks are the size its placement
    /// measured them (see `pin_chrome::menu_panel_sizes`).
    pub(super) dpi: u32,
}

/// What a repaint draws the Seek row's flyout from:
/// the panel it floats in beside the main menu's,
/// and the rows in it.
///
/// A value rather than a reference, for the reason
/// `PinMenuPaint` is.
pub(super) struct PinMenuFlyout {
    pub(super) popup: pin_chrome::MenuPopup,
    pub(super) rows: Vec<pin_chrome::MenuRow>,
    /// The row of the flyout the pointer is over, for its wash.
    pub(super) hover: Option<usize>,
}

/// What a pinned page's own page of the menu offers above the window's rows: the whole frame
/// selected, what is selected put on the clipboard, the find bar a query is typed into, and the next
/// place a query or the selection appears — the first two of them a hover's own text menu holds too
/// (see `show_text_preview_menu`).
#[derive(Clone, Copy, PartialEq, Eq)]
enum TextMenuRow {
    SelectAll,
    Copy,
    /// The find bar opened over the page — or asked for again where it is already open, at the query
    /// it was left with (see `text_find`).
    Find,
    /// The page taken to the next place a query appears in it, which is the bar's query where the bar
    /// is up and what is selected where it is not: a window nobody may type in can still offer the
    /// find a selection is (see `find_next`).
    FindNext,
    /// The rule between the page's own commands and the window's rows under them.
    Separator,
}

/// The rows a pinned page's own page of the menu holds, from the top of the panel down, above the
/// rows the pin shares with the bubble.
const TEXT_MENU_ROWS: [TextMenuRow; 5] = [
    TextMenuRow::SelectAll,
    TextMenuRow::Copy,
    TextMenuRow::Find,
    TextMenuRow::FindNext,
    TextMenuRow::Separator,
];

impl TextMenuRow {
    /// What the row is written as: a command's own name, and nothing at all on a rule.
    fn label(self) -> String {
        match self {
            TextMenuRow::SelectAll => crate::lang::tr!("pin.menu.select_all"),
            TextMenuRow::Copy => crate::lang::tr!("pin.menu.copy"),
            TextMenuRow::Find => crate::lang::tr!("pin.menu.find"),
            TextMenuRow::FindNext => crate::lang::tr!("pin.menu.find_next"),
            TextMenuRow::Separator => String::new(),
        }
    }

    /// The mark the row carries: a command is a row that answers on the spot, and a rule carries
    /// the hairline between the two groups (see `pin_chrome::MenuMark`).
    fn mark(self) -> pin_chrome::MenuMark {
        match self {
            TextMenuRow::Separator => pin_chrome::MenuMark::Separator,
            TextMenuRow::SelectAll
            | TextMenuRow::Copy
            | TextMenuRow::Find
            | TextMenuRow::FindNext => pin_chrome::MenuMark::None,
        }
    }
}

/// The rows a pinned page's own page of the menu holds, above the rows the pin shares with the
/// bubble.
fn text_menu_rows() -> Vec<pin_chrome::MenuRow> {
    TEXT_MENU_ROWS
        .iter()
        .map(|row| pin_chrome::MenuRow {
            label: row.label(),
            mark: row.mark(),
            // The page's own four commands and the rule between them are the page's to answer
            // whenever it is showing: none of them is a road out of the pin (see
            // `pin_chrome::MenuRow::disabled`).
            disabled: false,
        })
        .collect()
}

/// What a press on one of a pinned page's own rows asks, answering whether the panel stays up:
/// every command answers and goes away the way a menu a command was chosen in does, while a rule is
/// not a row a hand answers at all.
unsafe fn text_menu_row_press(hwnd: HWND, row: TextMenuRow) -> bool {
    match row {
        TextMenuRow::SelectAll => select_all_text_preview(hwnd),
        TextMenuRow::Copy => {
            copy_text_preview(hwnd);
        }
        // The bar is opened and searched at once rather than on the next tick: the row was chosen
        // from a panel a press put up, and the search it starts is the same work `Find Next` below
        // it has always done on the spot (see `text_find::settle`).
        TextMenuRow::Find => {
            text_find::open_text_find();
            text_find::settle(hwnd);
        }
        TextMenuRow::FindNext => find_next_in_text_preview(hwnd),
        TextMenuRow::Separator => return true,
    }

    false
}

/// The rows a pinned window's own menu puts above its own rows for a copy of what is written on
/// it: the caption's written line holds the file's path, name and details, while the persistent
/// `Info Panel` holds the details alone. The rule marks them off from the window's own rows (see
/// `PinMenuPage::CaptionText` and `PinMenuPage::InfoPanel`).
#[derive(Clone, Copy, PartialEq, Eq)]
enum CopyMenuRow {
    CopyPath,
    CopyFilename,
    CopyDetails,
    Separator,
}

const CAPTION_COPY_ROWS: [CopyMenuRow; 4] = [
    CopyMenuRow::CopyPath,
    CopyMenuRow::CopyFilename,
    CopyMenuRow::CopyDetails,
    CopyMenuRow::Separator,
];

/// The rows the persistent `Info Panel`'s right-click menu puts above the pin's own rows.
const INFO_PANEL_MENU_ROWS: [CopyMenuRow; 2] = [CopyMenuRow::CopyDetails, CopyMenuRow::Separator];

impl CopyMenuRow {
    fn label(self) -> String {
        match self {
            CopyMenuRow::CopyPath => crate::lang::tr!("pin.menu.copy_path"),
            CopyMenuRow::CopyFilename => crate::lang::tr!("pin.menu.copy_filename"),
            CopyMenuRow::CopyDetails => crate::lang::tr!("pin.menu.copy_details"),
            CopyMenuRow::Separator => String::new(),
        }
    }

    fn mark(self) -> pin_chrome::MenuMark {
        match self {
            CopyMenuRow::Separator => pin_chrome::MenuMark::Separator,
            CopyMenuRow::CopyPath | CopyMenuRow::CopyFilename | CopyMenuRow::CopyDetails => {
                pin_chrome::MenuMark::None
            }
        }
    }
}

/// One page's copy rows as the panel draws them, with `Copy Details` faded where there is nothing
/// to copy — the way every other disabled row is drawn (see `pin_chrome::MenuRow::disabled`).
fn copy_menu_rows(rows: &[CopyMenuRow], detail: &str) -> Vec<pin_chrome::MenuRow> {
    rows.iter()
        .map(|row| pin_chrome::MenuRow {
            label: row.label(),
            mark: row.mark(),
            disabled: matches!(row, CopyMenuRow::CopyDetails) && detail.is_empty(),
        })
        .collect()
}

/// The rows a right-click on the caption's written line puts above the window's own rows: what
/// the file is called, where it lives and what its caption says about it, with the rule before the
/// window's rows. `Copy Details` is faded where the caption has no facts to copy — `Filename Only`
/// and a file with nothing to say — and a press on a faded row answers nothing, the way every
/// other disabled row does (see `pin_chrome::MenuRow::disabled`).
fn caption_copy_menu_rows(pin: &PinnedPreview) -> Vec<pin_chrome::MenuRow> {
    let detail = pin.info.detail_in(current_pin_info_mode());
    copy_menu_rows(&CAPTION_COPY_ROWS, &detail)
}

/// The rows a right-click on the persistent `Info Panel` puts above the pin's own rows: the whole
/// of the file's details the panel stands for, faded where there are none to copy.
fn info_panel_menu_rows(pin: &PinnedPreview) -> Vec<pin_chrome::MenuRow> {
    let detail = pin_info_panel::details_for(pin);
    copy_menu_rows(&INFO_PANEL_MENU_ROWS, &detail)
}

/// The file's path as Explorer's own `Copy as path` writes it: the Shell's verbatim prefix off
/// and the path in double quotes, so a pasted name holding spaces stays one name.
pub(super) fn caption_copy_path(path: &Path) -> String {
    format!("\"{}\"", plain_path(path))
}

/// Put a file's details on the clipboard, answering whether there was anything to copy: the one
/// road both the caption menu's `Copy Details` row and the persistent `Info Panel`'s own menu
/// command take.
pub(super) unsafe fn copy_details_text(hwnd: HWND, details: &str) -> bool {
    if details.is_empty() {
        return false;
    }
    let _ = unsafe { write_clipboard_text(hwnd, details) };
    true
}

/// What a press on a `Copy Details` row does with `details`: a copy answers and closes the menu
/// the way a command row does, while there being nothing to copy leaves the panel standing.
unsafe fn copy_details_row_press(hwnd: HWND, details: &str) -> bool {
    !unsafe { copy_details_text(hwnd, details) }
}

/// What a press on one of the caption's copy rows does, answering whether the panel stays up:
/// a copy answers and closes the menu the way a command row does, a rule stays, and a faded
/// `Copy Details` is a press on nothing and leaves the panel standing.
unsafe fn caption_copy_row_press(hwnd: HWND, row: CopyMenuRow) -> bool {
    match row {
        CopyMenuRow::Separator => return true,
        CopyMenuRow::CopyPath => {
            if let Some(path) = open_pinned_row() {
                let text = caption_copy_path(&path);
                let _ = unsafe { write_clipboard_text(hwnd, &text) };
            }
        }
        CopyMenuRow::CopyFilename => {
            if let Some(path) = open_pinned_row() {
                if let Some(name) = path.file_name() {
                    let text = name.to_string_lossy().into_owned();
                    let _ = unsafe { write_clipboard_text(hwnd, &text) };
                }
            }
        }
        CopyMenuRow::CopyDetails => {
            let info_mode = current_pin_info_mode();
            let detail = pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| pin.info.detail_in(info_mode)))
                .unwrap_or_default();
            return unsafe { copy_details_row_press(hwnd, &detail) };
        }
    }
    false
}

/// What a press on one of the persistent `Info Panel`'s own rows does, answering whether the
/// panel stays up: `Copy Details` copies the whole of the file's details, and the rule stays like
/// every rule does.
unsafe fn info_panel_menu_row_press(hwnd: HWND, row: CopyMenuRow) -> bool {
    match row {
        CopyMenuRow::CopyDetails => {
            let detail = pin_info_panel::panel_details_text();
            unsafe { copy_details_row_press(hwnd, &detail) }
        }
        _ => true,
    }
}

/// How long the pointer rests on a row that opens a flyout before it opens:
/// the Windows-like hover delay, long enough that a hand on its way
/// across the row does not open a panel it did not mean to, and short
/// enough that a hand meaning to use the row does not wait (see
/// `refresh_pin_menu`).
const PIN_MENU_HOVER_DELAY: Duration = Duration::from_millis(150);

/// The ways a pinned sound can start, in the order the menu lists them:
/// the same four, in the same order, the tray's own
/// `Volume → Pin Mode Audio Seek` submenu offers (see
/// `shell::tray::ids::AUDIO_SEEK_CHOICES`), held here because that
/// list is the tray's own and this is the card's.
const SEEK_CHOICES: [AudioSeek; 4] = [
    AudioSeek::Remember,
    AudioSeek::Start,
    AudioSeek::Middle,
    AudioSeek::Random,
];

/// What each of the seek choices is listed as: the words the tray lists the same four under (see
/// `shell::tray::submenus::audio_seek_label`), without the mark that menu puts on the default — the
/// card's menu marks the one in force instead (see `menu_rows`). Read from the language files where
/// the flyout is built, so the card's menu and the tray's say the same words in the same language.
fn seek_choice_label(choice: AudioSeek) -> String {
    match choice {
        AudioSeek::Remember => crate::lang::tr!("tray.audio_seek.remember"),
        AudioSeek::Start => crate::lang::tr!("tray.audio_seek.start"),
        AudioSeek::Middle => crate::lang::tr!("tray.audio_seek.middle"),
        AudioSeek::Random => crate::lang::tr!("tray.audio_seek.random"),
    }
}

/// One row of the card's menu, named rather than numbered: the rows a hand counts are the
/// rows themselves, and the number one of them sits at moves the moment another is put in
/// above it. A press, a hover and a flyout are all answered against the name, which is the
/// thing that says what the row does (see `PIN_MENU_ROWS`).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum PinMenuRow {
    /// Turn the playlist band under the card over: the rows of the pin's own walk, which the next
    /// pin comes up with as this one left them (see `pin_playlist`).
    ///
    /// It stands above the rule rather than among the settings below it because it is not a setting
    /// the pin plays by: it is a band of this window, opened and closed from here.
    Playlist,
    /// Collapse the pin into the round bubble it leaves on the desktop.
    ToBubble,
    /// Hand this window to a process of its own, where the file in it is nobody's preview: no
    /// hover, no listing, nothing this app's Explorer watch can reach (see `pin_detach` and
    /// `crate::app::detach`).
    ///
    /// It stands above the two collapses and the close because it is the same kind of row: the pin
    /// stops being this process's pin, and what is left in hand is a window of its own.
    Detach,
    /// Collapse the pin into the app's own stand-in in the taskbar.
    ToTaskbar,
    /// Take the pin down.
    Close,
    /// The rule between two groups of rows: one between the ways out of the pin and the
    /// playback it holds, and one between that and the settings the pin plays by.
    Separator,
    /// Hold what is playing where it stands, or set it going again: the same pause the card's
    /// clock and a Space in the window answer. It is named for what it will do, the way the
    /// bubble's own hold is (see `menu_rows`).
    Pause,
    /// The file after the one pinned, the same walk the card's own arrow takes.
    NextFile,
    /// The file before the one pinned.
    PreviousFile,
    /// Whether a forward step of the pin's walk shuffles: the one row that answers where it
    /// stands rather than opening a panel.
    Shuffle,
    /// The door the ends of file are chosen through.
    EndOfFile,
    /// The door the hover seeks are chosen through.
    HoverSeek,
    /// The door the pin mode seeks are chosen through.
    PinModeSeek,
    /// Hand the file to whatever the system has filed against it — the same hand-off the
    /// card's own `Open With` button makes (see `open_path_with_default_app`).
    OpenInDefaultApp,
    /// The Shell's own list of programs, the same dialog the card's `Open With...` button
    /// opens (see `show_open_with_dialog`).
    OpenWithList,
    /// Open Windows Explorer on the folder the file is in, with the file selected — the one row here
    /// that hands nothing to another program, and the one that leaves the card standing (see
    /// `reveal_in_explorer`).
    OpenPath,
    /// Show what the file is and what it says about itself: the modal details card, with the
    /// general facts and the metadata families the tray has switched on (see
    /// `crate::ui::details_card`).
    Details,
}

/// The rows the card's menu holds, from the top of the panel to the bottom: the band the card can
/// grow under itself, the rule, the two ways out of the pin, the rule, the playback of the file in
/// it, the rule again, the four settings the pin plays by — the shuffle that answers on the spot,
/// and the three doors the flyouts hang from — and, below the last of them, the rule and the three
/// rows that are about a file rather than about the window: the two ways out to another program and
/// the one that shows the file where it lives, which are the card's own buttons by another name (see
/// `card_menu_press`).
///
/// **The first row is a sound's alone**, and it is reachable on a sound's window because nothing
/// else reads this table: a window of another kind holds a bubble's own rows (see
/// `pinned_menu_paint`), and a band under a picture would be a second listing in a window that has
/// no walk of its own.
///
/// The same three doors are what the hover timers watch and what a press on any opens (see
/// `refresh_pin_menu`).
const PIN_MENU_ROWS: [PinMenuRow; 20] = [
    PinMenuRow::Playlist,
    PinMenuRow::Separator,
    PinMenuRow::Detach,
    PinMenuRow::ToBubble,
    PinMenuRow::ToTaskbar,
    PinMenuRow::Close,
    PinMenuRow::Separator,
    PinMenuRow::Pause,
    PinMenuRow::NextFile,
    PinMenuRow::PreviousFile,
    PinMenuRow::Separator,
    PinMenuRow::Shuffle,
    PinMenuRow::EndOfFile,
    PinMenuRow::HoverSeek,
    PinMenuRow::PinModeSeek,
    PinMenuRow::Separator,
    PinMenuRow::OpenInDefaultApp,
    PinMenuRow::OpenWithList,
    PinMenuRow::OpenPath,
    PinMenuRow::Details,
];

impl PinMenuRow {
    /// What the row is written as: a rule carries nothing at all, because there is nothing on
    /// one to read. The hold is named for what it will do rather than for what it already does,
    /// the way the bubble's own hold is (see `bubble_menu_row_label`): `Pause` while the sound is
    /// playing and `Play` while it is held — the same answer the card's own play button gives
    /// (see `a_sound_is_playing`).
    fn label(self, playing: bool) -> String {
        match self {
            PinMenuRow::Playlist => crate::lang::tr!("pin.menu.playlist"),
            PinMenuRow::ToBubble => crate::lang::tr!("pin.menu.to_bubble"),
            PinMenuRow::Detach => crate::lang::tr!("pin.menu.detach"),
            PinMenuRow::ToTaskbar => crate::lang::tr!("pin.menu.to_taskbar"),
            PinMenuRow::Close => crate::lang::tr!("pin.menu.close"),
            PinMenuRow::Separator => String::new(),
            PinMenuRow::Pause if playing => crate::lang::tr!("pin.menu.pause"),
            PinMenuRow::Pause => crate::lang::tr!("pin.menu.play"),
            PinMenuRow::NextFile => crate::lang::tr!("pin.menu.next_file"),
            PinMenuRow::PreviousFile => crate::lang::tr!("pin.menu.previous_file"),
            PinMenuRow::Shuffle => crate::lang::tr!("pin.menu.shuffle"),
            PinMenuRow::EndOfFile => crate::lang::tr!("pin.menu.end_of_file"),
            PinMenuRow::HoverSeek => crate::lang::tr!("pin.menu.hover_seek"),
            PinMenuRow::PinModeSeek => crate::lang::tr!("pin.menu.pin_mode_seek"),
            PinMenuRow::OpenInDefaultApp => crate::lang::tr!("pin.menu.open_in_default_app"),
            PinMenuRow::OpenWithList => crate::lang::tr!("pin.menu.open_with_list"),
            PinMenuRow::OpenPath => crate::lang::tr!("pin.menu.open_path"),
            PinMenuRow::Details => crate::lang::tr!("pin.menu.details"),
        }
    }

    /// The mark the row carries: a rule, a door to a flyout, the check the shuffle is the face
    /// of, and nothing at all for a row that answers on the spot.
    fn mark(self) -> pin_chrome::MenuMark {
        match self {
            PinMenuRow::Separator => pin_chrome::MenuMark::Separator,
            PinMenuRow::EndOfFile | PinMenuRow::HoverSeek | PinMenuRow::PinModeSeek => {
                pin_chrome::MenuMark::Door
            }
            PinMenuRow::Shuffle => pin_chrome::MenuMark::Check(pin_audio_shuffle()),
            PinMenuRow::Playlist => pin_chrome::MenuMark::Check(pin_playlist::the_band_is_open()),
            PinMenuRow::ToBubble
            | PinMenuRow::Detach
            | PinMenuRow::ToTaskbar
            | PinMenuRow::Close
            | PinMenuRow::Pause
            | PinMenuRow::NextFile
            | PinMenuRow::PreviousFile
            | PinMenuRow::OpenInDefaultApp
            | PinMenuRow::OpenWithList
            | PinMenuRow::OpenPath
            | PinMenuRow::Details => pin_chrome::MenuMark::None,
        }
    }
}

/// Where a row of the card's menu sits in the panel, by name rather than by the number it
/// happens to be at: what a press and a hover are answered against (see `PIN_MENU_ROWS`).
fn row_of(row: PinMenuRow) -> Option<usize> {
    PIN_MENU_ROWS.iter().position(|held| *held == row)
}

/// The rows the card's menu holds: the two ways out of the pin, the playback of the file in
/// it, and the settings the pin plays by — the door that opens the end-of-file choices, the
/// check that says whether a forward step of the pin's walk shuffles, and the door that opens
/// the seek choices.
///
/// The two doors carry no mark of their own: what each choice is, is the flyout's to say, and
/// what says a row opens one is the arrow at its own right (see `pin_chrome::MenuMark::Door`).
/// The row between them is the one that answers here, and it carries the check the setting has
/// now (see `pin_audio_shuffle`).
///
/// Read out of the configuration at the paint rather than remembered, so that a
/// change to the setting shows the moment it is made, from wherever it was made —
/// the same setting the tray's own `End of File` submenu writes (see `menu_rows`).
///
/// The hold is named at the paint as well, from what the player behind the card is doing:
/// `Pause` while the sound is playing and `Play` while it is held (see
/// `a_sound_is_playing`).
///
/// The rows a hand counts here are the rows themselves, with no rule between them: the doors
/// the flyouts hang from are named rather than numbered (see `row_of` and
/// `pinned_menu_paint`).
///
/// `detached` is whether this process is a window of its own rather than a pin of the tray app's,
/// which is the one thing the rows say about themselves: the hand-off row is still listed — it is
/// where the road out of being a pin stood — and it is listed faded, because a window of its own has
/// nothing left to hand on (see `pin_chrome::MenuRow::disabled` and `app::detach`).
pub(super) fn menu_rows(detached: bool) -> Vec<pin_chrome::MenuRow> {
    let playing = a_sound_is_playing();
    PIN_MENU_ROWS
        .iter()
        .map(|row| pin_chrome::MenuRow {
            label: row.label(playing),
            mark: row.mark(),
            disabled: *row == PinMenuRow::Detach && detached,
        })
        .collect()
}

/// The ends of file a pinned sound can have, in the order the tray's own `End of File`
/// submenu offers them (see `shell::tray::ids::PIN_END_OF_FILE_CHOICES`), held here
/// because that list is the tray's own and this is the card's.
const END_OF_FILE_CHOICES: [PinEndOfFile; 3] = [
    PinEndOfFile::Pause,
    PinEndOfFile::Loop,
    PinEndOfFile::Continue,
];

/// What each of the end-of-file choices is listed as: the words the tray lists the same three
/// under, without the mark that menu puts on the default — the card's menu marks the one in force
/// instead (see `end_of_file_rows`). The tray's own keys, read where the flyout is built.
fn end_of_file_choice_label(choice: PinEndOfFile) -> String {
    match choice {
        PinEndOfFile::Pause => crate::lang::tr!("tray.end_of_file.pause"),
        PinEndOfFile::Loop => crate::lang::tr!("tray.end_of_file.loop"),
        PinEndOfFile::Continue => crate::lang::tr!("tray.end_of_file.continue"),
    }
}

/// The rows the End of File row's flyout holds: the three ends the pin can have, in the order
/// the tray lists them in, with the one the pin plays by carrying its disc.
///
/// All three are one radio group — the sound goes round, steps on, or is left where it ended —
/// so there is no switch above them and no rule between anything, and the first row of the
/// flyout is the first end a hand reads (see `pinned_menu_press`).
///
/// Read out of the configuration at the paint rather than remembered, so that a
/// change to the setting shows the moment it is made, from wherever it was made —
/// the same setting the tray's own `End of File` submenu writes (see `menu_rows`).
pub(super) fn end_of_file_rows() -> Vec<pin_chrome::MenuRow> {
    let current = pin_mode_audio_end_of_file();
    END_OF_FILE_CHOICES
        .iter()
        .map(|choice| pin_chrome::MenuRow {
            label: end_of_file_choice_label(*choice),
            // A choice a pin plays by is one a window of any kind has: what became of the window is
            // no part of the sound in it (see `pin_chrome::MenuRow::disabled`).
            disabled: false,
            mark: if *choice == current {
                pin_chrome::MenuMark::Bullet
            } else {
                pin_chrome::MenuMark::None
            },
        })
        .collect()
}

fn seek_choice_rows(current: AudioSeek) -> Vec<pin_chrome::MenuRow> {
    SEEK_CHOICES
        .iter()
        .map(|choice| pin_chrome::MenuRow {
            label: seek_choice_label(*choice),
            // A seek choice is a choice a window of any kind has (see `pin_chrome::MenuRow::disabled`).
            disabled: false,
            mark: if *choice == current {
                pin_chrome::MenuMark::Bullet
            } else {
                pin_chrome::MenuMark::None
            },
        })
        .collect()
}

/// The rows the Hover Seek row's flyout holds: the four
/// seek choices, in the order the tray lists them
/// in, with the one the hover preview plays by carrying its
/// disc.
pub(super) fn hover_seek_rows() -> Vec<pin_chrome::MenuRow> {
    seek_choice_rows(hover_audio_seek())
}

/// The rows the Pin Mode Seek row's flyout holds: the four
/// seek choices, in the order the tray lists them
/// in, with the one the pin plays by carrying its
/// disc.
pub(super) fn pin_mode_seek_rows() -> Vec<pin_chrome::MenuRow> {
    seek_choice_rows(pin_mode_audio_seek())
}

/// Where a hovered sound starts, which is the audio setting's answer.
fn hover_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.audio_seek)
        .unwrap_or(DEFAULT_AUDIO_SEEK)
}

fn set_hover_audio_seek(seek: AudioSeek) {
    if let Ok(mut config) = CONFIG.lock() {
        config.audio_seek = seek;
        config.save();
    }
}

/// Where a pinned sound starts, which is the pin's own setting's answer.
fn pin_mode_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_seek)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_SEEK)
}

/// What a pinned sound does at the end of its file — the same setting the tray's own
/// `End of File` submenu writes. A lock that cannot be taken is answered with the default
/// rather than with nothing, because a row that says nothing is a row a hand cannot read.
fn pin_mode_audio_end_of_file() -> PinEndOfFile {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_end_of_file)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_END_OF_FILE)
}

/// Whether a forward step of a pinned sound's walk is a random sound of the folder rather than
/// the one beside it — the same setting the tray's own `Shuffle` row writes, asked the way the
/// end of file above it is.
fn pin_audio_shuffle() -> bool {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_shuffle)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_SHUFFLE)
}

/// The end of file and the shuffle, and where a pinned sound starts, written
/// the way every setting this app's own menus write is: under the
/// configuration's lock and saved (see
/// `shell::tray::commands::setters`).
fn set_pin_audio_end_of_file(end_of_file: PinEndOfFile) {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_end_of_file = end_of_file;
        config.save();
    }
}

/// The check the `Shuffle` row carries, turned over where it is pressed: the row answers on
/// the spot rather than opening a flyout of its own (see `pinned_menu_press`).
///
/// **The band's rows are the walk's order, and that order is drawn by the setting this press just
/// turned over**: a band left drawing the order from before it is a list the first **Next** does not
/// walk, because a walk asking for a shuffle the order in hand was not drawn with spawns another (see
/// `answer_pin_job`). So the walk is asked again, the way the band's own turn-over asks it — as a
/// message rather than from here, because this is the card's press and the pin's lock is held across
/// it (see `pin_walk::ask_the_walk_again`).
fn toggle_pin_audio_shuffle() {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_shuffle = !config.pin_mode_audio_shuffle;
        config.save();
    }

    if pin_playlist::the_band_is_open() {
        send_preview(PreviewMessage::PinWalkAgain);
    }
}

fn set_pin_mode_audio_seek(seek: AudioSeek) {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_seek = seek;
        config.save();
    }
}

/// Whether the pin that is up has the card's menu up, or nothing for a pin that is not there.
///
/// It is what the player's own raises are held off by while the panel is up (see `player_order`):
/// the panel floats in a window of this app's own over the film, so a raise puts the film over it,
/// and the panel is back only on the tick's own `render_pin_menu` — a menu that blinks wherever it
/// overlaps the picture. The same question as `pin_volume_open`, asked of the other panel a pin
/// floats (see `pin_menu_window`).
pub(super) fn pin_menu_open() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.open && !pin.collapsed))
        .unwrap_or(false)
}

/// Where the card's menu floats, or nothing while it is closed: the
/// panel anchored at the point the right-click that opened it landed,
/// holding the rows of the page it is showing.
///
/// It is asked of the pin rather than recomputed at the paint, so that
/// the panel drawn is the panel a press is answered against (see
/// `pinned_volume_geometry`).
pub(super) fn pinned_menu_geometry() -> Option<PinMenuPaint> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    pin.menu.open.then(|| pinned_menu_paint(pin))
}

/// The menu as it is painted: the rows the main
/// page holds, the panel anchored at the point the
/// right-click that opened it landed, and the
/// flyout the row under the hand opens beside it.
///
/// The panel is anchored at the pin's own remembered click point, on the
/// screen, and held inside the display's own work area by the placement (see
/// `pin_chrome::menu_popup_from_point`), so a panel opened on a hand near an edge is
/// a panel a hand can still reach.
fn pinned_menu_paint(pin: &PinnedPreview) -> PinMenuPaint {
    // The rows the pin's menu is the face of: a sound's card holds its own — the two ways out of
    // the pin, the playback of the file in it, and the settings it plays by — while every other
    // kind holds the rows a bubble's menu holds, which is the same menu under the same press, less
    // the settings on a panel the right-click opened out on the media (see
    // `bubble_menu_chrome_rows`). The persistent `Info Panel`'s own page stands above whichever
    // rows the pin holds, the way the caption's and the page's commands do.
    let card = pin_shows_an_audio_card(pin);
    let kind = current_media_type();
    let page = pin.menu.page.over(kind);
    // Whether this process is a window of its own, which is the one thing the rows are told rather
    // than read: a hand-off row is a road a pin has and a window of its own has spent (see
    // `menu_rows` and `bubble_menu_chrome_rows`).
    let detached = crate::app::detach::is_detached();
    let rows = if card {
        let mut rows = if page == PinMenuPage::InfoPanel {
            info_panel_menu_rows(pin)
        } else {
            Vec::new()
        };
        rows.extend(menu_rows(detached));
        rows
    } else {
        // A right-click in the text of a pinned page holds the page's own two commands above the
        // rows the pin shares with the bubble (see `PinMenuPage::Text`).
        let mut rows = match page {
            PinMenuPage::Text => text_menu_rows(),
            PinMenuPage::CaptionText => caption_copy_menu_rows(pin),
            PinMenuPage::InfoPanel => info_panel_menu_rows(pin),
            PinMenuPage::Chrome | PinMenuPage::Body => Vec::new(),
        };
        rows.extend(bubble_menu_chrome_rows(
            kind,
            pin_media_is_playing(pin),
            // The window's own menu is a pin still standing in it, so it holds the way out
            // into the bubble a bubble's own menu has none of, and the maximize its caption
            // carries (see `bubble_menu_rows`).
            true,
            // The settings are the chrome's rows: a right-click out on the media asks for
            // the file rather than for the window it is drawn in (see `PinMenuPage`).
            page.settings(),
            // A window that is maximized is one the row offers to put back, the way the
            // caption's own maximize button does (see `pin_restore_box`).
            pin.restore.is_some(),
            // Whether this process is a window of its own, which is what the hand-off row says
            // of itself here as well (see `bubble_menu_chrome_rows`).
            detached,
        ));
        rows
    };
    // The End of File row's flyout where it is up, else Hover Seek, else Pin Mode Seek:
    // only one flyout is ever up, so the one that is up is the panel's, and all hang off
    // rows only a sound's card carries (see `refresh_pin_menu`).
    let choices = if !card {
        None
    } else if pin.menu.end_of_file {
        Some(end_of_file_rows())
    } else if pin.menu.hover_seek {
        Some(hover_seek_rows())
    } else if pin.menu.pin_mode_seek {
        Some(pin_mode_seek_rows())
    } else {
        None
    };
    // Which row of the main menu the flyout hangs from: the row the hand opened it from,
    // which is the named door that flyout hangs from, wherever the panel now holds it (see
    // `row_of`).
    let own_rows = if card && page == PinMenuPage::InfoPanel {
        INFO_PANEL_MENU_ROWS.len()
    } else {
        0
    };
    let hang_row = row_of(if pin.menu.end_of_file {
        PinMenuRow::EndOfFile
    } else if pin.menu.hover_seek {
        PinMenuRow::HoverSeek
    } else {
        PinMenuRow::PinModeSeek
    })
    .map(|row| row + own_rows)
    .unwrap_or(0);
    // The panel is placed on the screen rather than inside the card: the window it is drawn
    // in is one of its own over the display's work area, so the room a panel is held
    // inside is the display's own and not the card's — which is what lets a menu taller
    // than the card keep every one of its rows, and what keeps the flyout on the right of
    // the menu until the right edge of the screen says otherwise (see `pin_menu_window`).
    // The placement is asked in the work area's own coordinates and the panels are moved
    // onto the screen afterwards, because a press on one is answered in the screen's own.
    let screen = work_area_at(pin.menu.point.0, pin.menu.point.1);
    let point = (
        pin.menu.point.0 - screen.left,
        pin.menu.point.1 - screen.top,
    );
    let width = screen.right - screen.left;
    let height = screen.bottom - screen.top;

    // The flyout's own placement is what says where the main
    // menu itself is, because the two panels are placed together
    // to keep both of them inside the window (see
    // `pin_chrome::menu_flyout_from_menu`). With the flyout down,
    // the main menu is placed alone — and carries the same arrow
    // the flyout's placement answers, both placements asking the
    // one tier the flyout opens in, so a row that opens one points the way
    // its flyout opens whether the flyout is up or not.
    let (popup, flyout) = match choices {
        Some(choices) => {
            let placed = pin_chrome::menu_flyout_from_menu(
                &pin_chrome::menu_popup_from_point(point, width, height, pin.dpi, &rows),
                width,
                height,
                pin.dpi,
                hang_row,
                &choices,
            );
            (
                pin_chrome::menu_popup_shifted(&placed.menu, screen.left, screen.top),
                Some(PinMenuFlyout {
                    popup: pin_chrome::menu_popup_shifted(&placed.popup, screen.left, screen.top),
                    rows: choices,
                    hover: pin.menu.hover_flyout,
                }),
            )
        }
        None => (
            pin_chrome::menu_popup_shifted(
                &pin_chrome::menu_popup_from_point(point, width, height, pin.dpi, &rows),
                screen.left,
                screen.top,
            ),
            None,
        ),
    };

    PinMenuPaint {
        popup,
        rows,
        hover: pin.menu.hover_main,
        flyout,
        dpi: pin.dpi,
    }
}

/// Ask the card's menu about the pointer, on the tick that already drives
/// the pin's chrome, answering whether anything about it changed — which is
/// whether the window owes a repaint for it.
///
/// Three things are settled here and nowhere else, because they are all
/// questions about where the pointer is right now rather than about anything
/// the window was sent: the row the pointer is on, which is washed; whether
/// the pointer has rested on a row that opens a flyout long enough for it to
/// open; and whether a flyout that is up is still wanted. A pointer that merely
/// crosses such a row opens nothing — the timer is cleared the moment it
/// leaves — and a flyout that is up stays up while the pointer is on its row,
/// in the gap between the panels, or on the flyout itself, and goes when
/// the pointer is on another row or off the menu entirely (see
/// `pin_chrome::menu_flyout_gap_holds`). Opening one flyout puts the other
/// away, so only one is ever up.
///
/// The pointer is read as a place on the screen, which is the coordinates the
/// panels are held in: they are drawn in a window of their own over the screen rather
/// than inside the card, so what the pointer has left is the menu itself rather than a
/// window it was standing over — and a wash or a flyout left up under a hand that is
/// gone is a mark on nothing.
pub(super) fn refresh_pin_menu(
    pin: &mut PinnedPreview,
    now: Instant,
    cursor: Option<(i32, i32)>,
) -> bool {
    if !pin.menu.open {
        return false;
    }

    let paint = pinned_menu_paint(pin);

    let at = cursor;

    let hover_main = at.and_then(|(x, y)| pin_chrome::menu_row_at(&paint.popup, x, y));
    let hover_flyout = paint
        .flyout
        .as_ref()
        .and_then(|flyout| at.and_then(|(x, y)| pin_chrome::menu_row_at(&flyout.popup, x, y)));

    // The End of File row, Hover Seek row, and Pin Mode Seek row are the doors the flyouts hang from, named rather
    // than numbered, whatever the panel holds (see `row_of`). The rows between them answer on
    // the spot or rule the two groups apart, so no timer watches them — a check is a press
    // rather than a rest, and a rule is nothing at all (see `pinned_menu_press`). The rows
    // counted here are the rows a hand counts, which for this
    // panel is every row of it.
    let own_rows = if pin_shows_an_audio_card(pin) && pin.menu.page == PinMenuPage::InfoPanel {
        INFO_PANEL_MENU_ROWS.len()
    } else {
        0
    };
    let on_end_of_file = row_of(PinMenuRow::EndOfFile)
        .map(|row| row + own_rows)
        .is_some_and(|row| hover_main == Some(row));
    let on_hover_seek = row_of(PinMenuRow::HoverSeek)
        .map(|row| row + own_rows)
        .is_some_and(|row| hover_main == Some(row));
    let on_pin_mode_seek = row_of(PinMenuRow::PinModeSeek)
        .map(|row| row + own_rows)
        .is_some_and(|row| hover_main == Some(row));
    // And the row the flyout that is up hangs from, which is the row the crossing between
    // the two panels is measured at (see `pinned_menu_paint`).
    let hang_row = if pin.menu.end_of_file {
        row_of(PinMenuRow::EndOfFile)
    } else if pin.menu.hover_seek {
        row_of(PinMenuRow::HoverSeek)
    } else if pin.menu.pin_mode_seek {
        row_of(PinMenuRow::PinModeSeek)
    } else {
        None
    }
    .map(|row| row + own_rows);

    // The timers: each starts when the pointer comes onto its row and is
    // cleared the moment it leaves, so a crossing opens nothing.
    let end_of_file_since = match on_end_of_file {
        true => pin.menu.end_of_file_since.or(Some(now)),
        false => None,
    };
    let hover_seek_since = match on_hover_seek {
        true => pin.menu.hover_seek_since.or(Some(now)),
        false => None,
    };
    let pin_mode_seek_since = match on_pin_mode_seek {
        true => pin.menu.pin_mode_seek_since.or(Some(now)),
        false => None,
    };
    let rested_end_of_file =
        end_of_file_since.is_some_and(|since| now.duration_since(since) >= PIN_MENU_HOVER_DELAY);
    let rested_hover_seek =
        hover_seek_since.is_some_and(|since| now.duration_since(since) >= PIN_MENU_HOVER_DELAY);
    let rested_pin_mode_seek =
        pin_mode_seek_since.is_some_and(|since| now.duration_since(since) >= PIN_MENU_HOVER_DELAY);

    // Whether a flyout that is up is still wanted: the pointer is on its row,
    // the gap, or the flyout itself.
    let in_flyout = hover_flyout.is_some()
        || paint.flyout.as_ref().is_some_and(|flyout| {
            hang_row.is_some_and(|hang_row| {
                at.is_some_and(|(x, y)| {
                    pin_chrome::menu_flyout_gap_holds(&paint.popup, &flyout.popup, hang_row, x, y)
                })
            })
        });
    let kept_end_of_file = on_end_of_file || (pin.menu.end_of_file && in_flyout);
    let kept_hover_seek = on_hover_seek || (pin.menu.hover_seek && in_flyout);
    let kept_pin_mode_seek = on_pin_mode_seek || (pin.menu.pin_mode_seek && in_flyout);

    let mut end_of_file = (pin.menu.end_of_file || rested_end_of_file) && kept_end_of_file;
    let mut hover_seek = (pin.menu.hover_seek || rested_hover_seek) && kept_hover_seek;
    let mut pin_mode_seek = (pin.menu.pin_mode_seek || rested_pin_mode_seek) && kept_pin_mode_seek;
    // Only one flyout is ever up: a hand that has rested on one row has left the
    // other, so the rested one wins and the kept one goes with the row it hung from.
    if rested_end_of_file {
        hover_seek = false;
        pin_mode_seek = false;
    } else if rested_hover_seek {
        end_of_file = false;
        pin_mode_seek = false;
    } else if rested_pin_mode_seek {
        end_of_file = false;
        hover_seek = false;
    }

    let changed = pin.menu.hover_main != hover_main
        || pin.menu.hover_flyout != hover_flyout
        || pin.menu.end_of_file != end_of_file
        || pin.menu.hover_seek != hover_seek
        || pin.menu.pin_mode_seek != pin_mode_seek
        || pin.menu.end_of_file_since != end_of_file_since
        || pin.menu.hover_seek_since != hover_seek_since
        || pin.menu.pin_mode_seek_since != pin_mode_seek_since;
    pin.menu.hover_main = hover_main;
    pin.menu.hover_flyout = hover_flyout;
    pin.menu.end_of_file = end_of_file;
    pin.menu.hover_seek = hover_seek;
    pin.menu.pin_mode_seek = pin_mode_seek;
    pin.menu.end_of_file_since = end_of_file_since;
    pin.menu.hover_seek_since = hover_seek_since;
    pin.menu.pin_mode_seek_since = pin_mode_seek_since;

    changed
}

/// A press on a pinned window with its menu up, answering whether it was the
/// menu's: a press on a row is that row's own and the menu answers it, while a
/// press anywhere else is a press that has left the panel, which puts the menu away.
///
/// Which rows a press is answered against is the pin's own answer as much as the
/// panel's is: a sound's card holds the card's menu, with its two doors and their
/// flyouts (see `card_menu_press`), while every other kind holds the rows it shares
/// with a bubble (see `shared_menu_press`).
///
/// Nothing is held, because a menu is a thing a
/// hand reads rather than a thing it carries: the press is answered
/// where it landed, and the panel is one paint away from being gone (see
/// `open_pin_menu`). The pointer itself is held while the menu is up —
/// taken in `open_pin_menu` and let go below with the menu — so a press
/// anywhere on the screen still arrives here to be answered, over whatever
/// window it was aimed at.
///
/// `x` and `y` are a place on the screen rather than in the card's own
/// window, because the panels are: the menu is drawn in a window of its own
/// over the screen (see `pin_menu_window`), and the card's own window is
/// the one holding the pointer that carried the press here.
pub(super) unsafe fn pinned_menu_press(hwnd: HWND, x: i32, y: i32) -> bool {
    let Some(paint) = pinned_menu_geometry() else {
        return false;
    };

    // Which menu the pin's own is, asked of the pin's own three facts rather than of the media's
    // kind, because those are what the rows were built from at the paint (see
    // `pin_shows_an_audio_card`).
    let (card, page) = pin_state()
        .and_then(|pinned| {
            pinned
                .pin()
                .map(|pin| (pin_shows_an_audio_card(pin), pin.menu.page))
        })
        .unwrap_or_default();
    let page = page.over(current_media_type());
    let pressed_row = pin_chrome::menu_row_at(&paint.popup, x, y);
    let on_menu_panel = point_in_panel(&paint.popup.panel, x, y)
        || paint
            .flyout
            .as_ref()
            .is_some_and(|f| point_in_panel(&f.popup.panel, x, y));
    let pressed_info_row = (page == PinMenuPage::InfoPanel)
        .then(|| pressed_row.and_then(|index| INFO_PANEL_MENU_ROWS.get(index)))
        .flatten()
        .copied();
    let stays_up = match pressed_info_row {
        Some(row) => unsafe { info_panel_menu_row_press(hwnd, row) },
        None => match card {
            true => card_menu_press(hwnd, &paint, x, y),
            false => shared_menu_press(hwnd, &paint, x, y),
        },
    };

    if on_menu_panel {
        note_pin_menu_pressed();
    }

    if !stays_up {
        // The pointer is kept while a hand-off is armed: the release that makes it has to arrive
        // here rather than at the program it raises (see `pin_menu_hand_off_release`).
        let hand_off_armed = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.menu.hand_off.is_some()))
            .unwrap_or(false);
        with_pin(|pin| pin.menu.open = false);
        // The menu held the pointer while it was up, so it lets it go
        // with it: a window still holding the pointer after its menu is
        // gone is a window every click on the desktop is delivered to
        // instead of whatever the click was aimed at.
        //
        // **The row the right-click named goes with it**, unless a hand-off is armed: a press on one of
        // the three file rows is about that row, and the release that makes the hand-off is what reads
        // it — a mark cleared here would be a menu that forgot which file it was pressed for. It is put
        // away where the hand-off is made, and by every other road out of the menu (see
        // `pin_menu_hand_off_release` and `pin_playlist::forget_the_row_a_menu_named`).
        if !hand_off_armed {
            pin_playlist::forget_the_row_a_menu_named();
            release_pin_capture(hwnd);
        }
    }
    render_layered_preview(hwnd);
    // And the window the menu was drawn in goes away with the panels that were
    // answered, or is painted again where a row left it standing — a flyout
    // opened, a check turned over (see `render_pin_menu`).
    render_pin_menu();

    true
}

/// Make the hand-off a press on one of the menu's last three rows armed, on the release that
/// follows it: the program the Shell starts for the file, the Shell's own list of programs, or the
/// folder the file is in.
///
/// The click is taken here rather than in the press for the same reason every caption button of
/// this app's opens on its release, and it matters more for these than anywhere else: each raises a
/// window under the hand, and a window raised while the mouse button is still down is a window that
/// gets the release — a click of its own it was never offered, which is how a press on `Open in
/// Default App` came to land in the program it started, and how the Shell's list came up with the
/// release already spent on it.
///
/// **The file is the row the right-click named**, where the band names one, and the file the pin is
/// showing otherwise: a hand that right-clicked a row of the playlist asked about that row, and a
/// hand that right-clicked anywhere else asked about what is playing (see
/// `pin_playlist::the_file_a_menu_named`). `Open Path` is the one row of the three that leaves the
/// pin standing — it hands nothing over, so there is nothing to get out from under: the sound goes on
/// playing while Explorer comes up on its folder with the file picked out (see `reveal_in_explorer`).
///
/// Answers whether a hand-off was armed, and whether the press was therefore this function's. The
/// pointer is given back here and the pin asked for its end the way the card's own two buttons ask
/// for it (see `pin_input`'s caption release). The end is noted as a hand-off rather than a close, so
/// that the Explorer hook does not read the file under the pointer as one the hand asked for and
/// raise a hover over the program it started (see `note_pin_handed_off`).
pub(super) unsafe fn pin_menu_hand_off_release(hwnd: HWND) -> bool {
    let hand_off = pin_state().and_then(|mut pinned| pinned.pin_mut()?.menu.hand_off.take());
    let Some(hand_off) = hand_off else {
        return false;
    };

    let _ = ReleaseCapture();

    if let Some(path) = open_pinned_row() {
        match hand_off {
            PinMenuHandOff::DefaultApp => open_path_with_default_app(&path, hwnd),
            // The Shell's list, carried onto the pin's own display on a thread of its own for the
            // same reason the caption button's is (see `carry_open_with_to`).
            PinMenuHandOff::OpenWithList => {
                let before = open_with_snapshot();
                show_open_with_dialog(&path);
                if let Some(box_) = window_origin(hwnd) {
                    let at = (box_.0, box_.1, box_.0 + box_.2, box_.1 + box_.3);
                    std::thread::spawn(move || carry_open_with_to(at, before));
                }
            }
            // The folder with the file picked out in it, and the pin is left exactly as it stands — no
            // capture to give back, no end to ask for. `SHOpenFolderAndSelectItems` is the Shell's own
            // selection, so the folder's window is reused where one is up rather than a second one
            // opened, and the file the hand is looking for is the row it comes up selected.
            PinMenuHandOff::OpenPath => {
                reveal_in_explorer(&path);
                // The row the menu named is the menu's mark on the band, and the menu is gone: it is put
                // away here, where the last thing that knew which row it was has finished with it (see
                // `pin_playlist::forget_the_row_a_menu_named`).
                pin_playlist::forget_the_row_a_menu_named();
                render_layered_preview(hwnd);
                return true;
            }
        }
        note_pin_handed_off();
        request_pin_end();
    }

    // The row the menu named goes with the menu, here as well: the hand-off above was made on the file
    // it stood for, and the pin is on its way down with it (see
    // `pin_playlist::forget_the_row_a_menu_named`).
    pin_playlist::forget_the_row_a_menu_named();
    render_layered_preview(hwnd);
    true
}

/// **The file the card's menu is about**: the row a right-click named while the playlist band was up
/// under it, and the file the pin is showing where it named no row (see
/// `pin_playlist::the_file_a_menu_named`).
///
/// It is asked at the release rather than at the press because a row's own file is the walk's, and
/// the walk is the loop's: what a press named is a row, and the row a file, and nothing of the walk
/// may be read under the pin's lock.
pub(super) fn open_pinned_row() -> Option<PathBuf> {
    pin_playlist::the_file_a_menu_named().or_else(pinned_path)
}

/// What a press on a row of the card's own menu means: a press on a door row opens its flyout
/// beside the menu and the panel stays up to hold it, a press on the `Shuffle` row turns the
/// check it carries over and leaves the panel up to show it, a row of a flyout is the choice
/// the pin plays by from then on and the whole menu goes away with it — while a press anywhere
/// else is a press that has left the menu, which puts both panels away.
///
/// The rows a hand counts are what a press is answered against, by name rather than by
/// number (see `row_of`); there is no rule inside
/// either flyout, so its first row is its first choice (see `pin_chrome::menu_row_at`).
///
/// Answers whether the panel stays up.
unsafe fn card_menu_press(hwnd: HWND, paint: &PinMenuPaint, x: i32, y: i32) -> bool {
    // The row the press landed on, if it landed on one: each panel's own
    // rows are what a press is answered against, and the pad around them
    // and everywhere outside both panels is not a row (see
    // `pin_chrome::menu_row_at`).
    let own_rows = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.page))
        .unwrap_or_default()
        .over(current_media_type())
        .own_rows();
    let pressed = pin_chrome::menu_row_at(&paint.popup, x, y)
        .and_then(|index| index.checked_sub(own_rows))
        .and_then(|index| PIN_MENU_ROWS.get(index).copied());

    match pressed {
        // The door the end-of-file choices come through: a press on it opens its flyout
        // beside the menu and the menu stays up, its rows still showing — the same doors the
        // hover opens, for a hand that has come to press rather than wait. Opening one puts
        // the other away, so only one is ever up.
        Some(PinMenuRow::EndOfFile) => {
            with_pin(|pin| {
                pin.menu.end_of_file = true;
                pin.menu.hover_seek = false;
                pin.menu.pin_mode_seek = false;
            });
            true
        }
        // The Hover Seek door.
        Some(PinMenuRow::HoverSeek) => {
            with_pin(|pin| {
                pin.menu.hover_seek = true;
                pin.menu.end_of_file = false;
                pin.menu.pin_mode_seek = false;
            });
            true
        }
        // The Pin Mode Seek door.
        Some(PinMenuRow::PinModeSeek) => {
            with_pin(|pin| {
                pin.menu.pin_mode_seek = true;
                pin.menu.end_of_file = false;
                pin.menu.hover_seek = false;
            });
            true
        }
        // The row that answers on the spot: a press turns the check over, and the panel
        // stays up with the mark it now carries — the one row of this menu a press does not
        // put away, because there is nothing to choose from and the mark is the answer.
        Some(PinMenuRow::Shuffle) => {
            toggle_pin_audio_shuffle();
            true
        }
        // The band under the card, turned over on the spot: the window it grows is the one the
        // panel is standing over, and the panel stays up with the check it now carries — the same
        // rule the shuffle row keeps, and for the same reason.
        Some(PinMenuRow::Playlist) => {
            with_pin(|pin| pin_playlist::toggle(pin));
            // The rows are built here rather than inside the toggle, because the toggle is reached
            // with the pin's own lock held and building them asks the pin's walk.
            pin_playlist::refresh_the_rows();
            true
        }
        // The two ways out of the pin are collapses that take the card off the screen with
        // them, so the menu goes away with the window it was opened over. The bubble stands
        // where the row was pressed rather than on the minimize button: the hand named a place
        // when it chose this row, and that place is where it clicked (see
        // `collapse_pin_to_at`).
        Some(PinMenuRow::ToBubble) => {
            ask_pin(PinCommand::MinimizeToAt(PinMinimizeTo::Bubble, (x, y)));
            false
        }
        // The window handed to a process of its own: the row goes away with the choice, and the
        // window it named is taken down by that process's first paint rather than by this press
        // (see `pin_detach`). A window that is already one of its own has nothing left to hand on:
        // its row is drawn faded, and a press on a row that is not a hand's is a press on nothing at
        // all — the panel stays up, where a press on a row that answered would have put it away (see
        // `pin_chrome::MenuRow::disabled`).
        Some(PinMenuRow::Detach) if crate::app::detach::is_detached() => true,
        Some(PinMenuRow::Detach) => {
            super::pin_detach::detach_the_pinned_window();
            false
        }
        Some(PinMenuRow::ToTaskbar) => {
            ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
            false
        }
        // Take the pin down: the same close the tray and the card's own close button ask for.
        Some(PinMenuRow::Close) => {
            ask_pin(PinCommand::Close);
            false
        }
        // The playback of the file in the card: every one of them goes through the loop the
        // way the key that asks for the same does, because the answer is a player begun or
        // ended rather than a state this window can set.
        Some(PinMenuRow::Pause) => {
            ask_pin(PinCommand::TogglePlayback);
            false
        }
        Some(PinMenuRow::NextFile) => {
            ask_pin(PinCommand::NextFile);
            false
        }
        Some(PinMenuRow::PreviousFile) => {
            ask_pin(PinCommand::PreviousFile);
            false
        }
        // The ways out to another program, armed here and made on the release: the program or the
        // Shell's list comes up under the hand, so raising it while the button is still down is
        // raising it for the release to land on (see `pin_menu_hand_off_release`). The menu goes
        // away as a choice's does, and the pin stays up until the button is let go of.
        //
        // **The file they are about is the row the right-click named** where the band names one: a
        // press on the media of a card with its playlist up asks for the row it landed beside, and
        // the row it named is washed from the moment the menu came up, so the file the menu would
        // hand over is the file the hand can see marked (see `pin_playlist::name_the_row_a_menu_is_over`).
        // With no row named it is the file the pin is showing, which is what these rows have always
        // meant.
        Some(PinMenuRow::OpenInDefaultApp) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::DefaultApp));
            false
        }
        Some(PinMenuRow::OpenWithList) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::OpenWithList));
            false
        }
        // The file's own folder: the one row here that hands nothing over — the pin stays up and goes
        // on playing while Explorer comes up on the folder the file is in, with the file picked out
        // (see `reveal_in_explorer`). Armed on the press and made on the release for the same reason
        // the two above are: Explorer's window comes up under the hand, and a window raised while the
        // mouse button is still down is a window that gets the release for a click of its own.
        Some(PinMenuRow::OpenPath) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::OpenPath));
            false
        }
        // The file's own answer about itself: a card of its facts and metadata, opened here and
        // waited on until it is closed. It is not a hand-off, so nothing is armed for the release;
        // the menu goes away as a choice's does and the pin stands exactly as it was.
        Some(PinMenuRow::Details) => {
            if let Some(path) = open_pinned_row() {
                unsafe { crate::ui::details_card::show(hwnd, &path) };
            }
            false
        }
        // A rule is not a row a hand answers, so a press on one is nothing at all: the menu
        // stays exactly where it is.
        Some(PinMenuRow::Separator) => true,
        None => match paint
            .flyout
            .as_ref()
            .and_then(|flyout| pin_chrome::menu_row_at(&flyout.popup, x, y))
        {
            // A row of the flyout: the one pressed is the one the pin
            // plays by from then on, and the whole menu goes away with
            // the answer — both panels, because the flyout is the
            // menu's own — the way a menu a choice was made in does. The
            // End of File flyout's rows are the ends of file; the Seek flyouts' are the seeks.
            Some(index) => {
                let (end_of_file_open, hover_seek_open) = pin_state()
                    .and_then(|pinned| {
                        pinned
                            .pin()
                            .map(|pin| (pin.menu.end_of_file, pin.menu.hover_seek))
                    })
                    .unwrap_or((false, false));
                if end_of_file_open {
                    if let Some(end_of_file) = END_OF_FILE_CHOICES.get(index) {
                        set_pin_audio_end_of_file(*end_of_file);
                    }
                } else if hover_seek_open {
                    if let Some(choice) = SEEK_CHOICES.get(index) {
                        set_hover_audio_seek(*choice);
                    }
                } else if let Some(choice) = SEEK_CHOICES.get(index) {
                    set_pin_mode_audio_seek(*choice);
                }
                false
            }
            // A press anywhere else is a press outside both panels,
            // which puts the whole menu away: the panels are over the
            // card, and a hand that has come for what is under them is
            // a hand that has left the menu.
            None => false,
        },
    }
}

/// What a press on the menu a pinned window shares with the bubble means: the rows a bubble's
/// menu holds, answered the same way on both menus wherever the two meet (see
/// `shared_menu_row_press`) — with the two rows the two walk differently handed their own roads,
/// `To Bubble` putting this pin away into a bubble centred on the place the hand pressed the row
/// rather than on a minimize button, and `To Taskbar` putting it away into the app's own place in
/// the taskbar from the window it is standing in, which is where the pin's own minimize button can
/// put it (see `PinCommand::MinimizeTo` and `PinCommand::MinimizeToAt`).
///
/// No row of this menu opens a flyout, so the panel is the whole of what a press is answered
/// against and a press outside it has left the menu (see `pinned_menu_paint`).
///
/// Answers whether the panel stays up.
unsafe fn shared_menu_press(hwnd: HWND, paint: &PinMenuPaint, x: i32, y: i32) -> bool {
    let page = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.page))
        .unwrap_or_default();
    // The kind is read once for both the page's own rows and the ones the pin shares with the
    // bubble, which are the same answer about what the panel is standing over.
    let kind = current_media_type();
    let page = page.over(kind);

    // The page's own rows stand above the ones the pin shares with the bubble, so a press on one
    // of them is the page's own and is answered before the shared rows are counted from the top
    // of the panel (see `PinMenuPage::own_rows`).
    let pressed_row = pin_chrome::menu_row_at(&paint.popup, x, y);
    if page == PinMenuPage::CaptionText {
        if let Some(row) = pressed_row.and_then(|index| CAPTION_COPY_ROWS.get(index)) {
            return unsafe { caption_copy_row_press(hwnd, *row) };
        }
    }
    if page == PinMenuPage::Text {
        if let Some(row) = pressed_row.and_then(|index| TEXT_MENU_ROWS.get(index)) {
            return text_menu_row_press(hwnd, *row);
        }
    }

    // The rows the panel was painted from are the rows a press is answered against, read the
    // way the paint reads them so that an index into the panel is an index into the pin's own
    // rows (see `bubble_menu_rows`).
    let pressed = pressed_row
        .and_then(|index| index.checked_sub(page.own_rows()))
        .and_then(|index| {
            bubble_menu_rows(kind, true, page.settings())
                .get(index)
                .copied()
        });

    match pressed {
        Some(row) => shared_menu_row_press(
            row,
            || ask_pin(PinCommand::MinimizeToAt(PinMinimizeTo::Bubble, (x, y))),
            || ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar)),
        ),
        // A press anywhere else is a press outside the panel, which puts the menu away: the
        // panel is over the window, and a hand that has come for what is under it is a hand
        // that has left the menu.
        None => false,
    }
}

/// Whether a point in a pinned window's own coordinates is **a model's band**, which is f3d's pointer
/// rather than this window's: a right or a middle press there is the engine's own (see
/// `f3d_player::answer_a_models_band`), and the window's menu is the chrome above it.
///
/// **The chrome is the whole of what the menu keeps**, and the caption is the only strip of it over a
/// model's picture: the media under that strip is the scene's, so the row a press landed in is the
/// answer — the strip is the same rows whether it is drawn above the picture or over it, which is
/// the answer `pin_right_click_page` gives the menu's own rows (see `pin_overlay_chrome`). A pin
/// collapsed into its bubble has no picture on screen at all, and its rows are the bubble's.
pub(super) fn pin_band_is_the_models(y: i32) -> bool {
    if current_media_type_try() != Some(MediaType::Model) {
        return false;
    }
    let Some(pinned) = pin_state() else {
        return false;
    };
    let Some(pin) = pinned.pin() else {
        return false;
    };

    !pin.collapsed && y >= pin.caption
}

/// The card's menu put up by a right-click on the pin's window, at the
/// point the right-click landed: a second right-click while the panel is
/// up moves it to the new point rather than putting it away.
///
/// **A right-click that lands over the playlist band names the row it landed on**, and that row is the
/// file the menu's three file rows are about — `Open in Default App`, `Open With...` and `Open Path` —
/// while the panel is up: it is washed a shade so that the file a hand has just asked about is the
/// file it can see marked, and every road the panel has out of clears the mark with it (see
/// `pin_playlist::name_the_row_a_menu_is_over`). A right-click anywhere else names no row, which is
/// the file the pin is showing, and the band is left exactly as it was.
///
/// Whether the point a right-click landed at is one the menu opens for, and which of its pages it
/// asks for, is not asked here but of the caller, which is the one that knows the window it landed
/// in: a point on a film's transport bar belongs to the player, and one on the text of a pinned
/// page asks for the page's own rows above the window's (see `pin_right_click_page`).
///
/// A menu put up is put up on the page the caller names and on its main rows alone,
/// both flyouts put away: a hand that opens the menu has
/// come for the choices, and they are one row away.
///
/// `x` and `y` are a place on the screen rather than in the card's own
/// window, which is the window the panel is placed against and the window
/// the press on it is answered in (see `pin_menu_window`).
pub(super) unsafe fn open_pin_menu(hwnd: HWND, x: i32, y: i32, page: PinMenuPage) {
    with_pin(|pin| {
        pin.menu.open = true;
        pin.menu.page = page;
        pin.menu.end_of_file = false;
        pin.menu.hover_seek = false;
        pin.menu.pin_mode_seek = false;
        pin.menu.point = (x, y);
        pin.menu.hover_main = None;
        pin.menu.hover_flyout = None;
        pin.menu.end_of_file_since = None;
        pin.menu.hover_seek_since = None;
        pin.menu.pin_mode_seek_since = None;
        pin.menu.hand_off = None;
    });
    // The row the press named, marked on the band under it: it is asked of the point the press landed
    // at, because the pointer is on the panel from here on and the panel is drawn in a window of its
    // own over the card (see `pin_playlist::name_the_row_a_menu_is_over`).
    pin_playlist::name_the_row_a_menu_is_over(hwnd, Some((x, y)));
    // The menu is this window's own, so the window takes the pointer while
    // it is up: a press anywhere else — another app, the taskbar — arrives
    // here first, and the first one puts the menu away rather than reaching
    // through to whatever was aimed at. Without it no outside press ever
    // reaches this window at all, and only the hook's poll sees one a tick
    // later, which is the press the menu stayed up through.
    let _ = SetCapture(hwnd);
    render_layered_preview(hwnd);
    render_pin_menu();
}

/// Which page of the window's own menu, if any, a right-click in row `y` of a pinned window asks
/// for, in the window's own coordinates.
///
/// The caption across the top of it is the window's own strip, and the only one the settings are
/// asked for from; the media under it is the file's, and the menu opened there holds the rows that
/// act on the file alone (see `PinMenuPage`).
///
/// The question is a row's rather than a point's because the two strips that are not the menu's
/// are as wide as the window: a kind that plays has the player's own bar along the bottom, where
/// a right-click is the bar's (see `pinned_transport_geometry`).
///
/// A pinned page of text is the one kind whose media is the window's to answer for: a right-click
/// in it opens the menu's text page — the page's own `Select All` and `Copy` above the window's
/// rows — rather than the menu the text holds on a hover, which is the page's own only while
/// there is no window around it (see `PinMenuPage`).
///
/// A sound's card is the one kind with neither a bar nor a caption — the card is all of it, its
/// own title and controls drawn inside it — so every row of it is the menu's, which is where the
/// menu came from (see `pin_shows_an_audio_card`).
///
/// A kind whose media is a window of somebody else's — FFmpeg's player, the browser an engine page
/// is drawn by — never sends the band's right-clicks here at all: the window standing in the band
/// takes them, and the caption above it is the way to this menu.
pub(super) fn pin_right_click_page(y: i32) -> Option<PinMenuPage> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    if pin_shows_an_audio_card(pin) {
        return Some(PinMenuPage::Chrome);
    }

    // The bar a film plays by, which is the strip along the bottom of its window: the same band a
    // press is asked about, read off the pin already in hand rather than through
    // `pinned_transport_geometry`, which would take this very state's lock again (see
    // `pinned_transport_press`).
    if pinned_transport_bar_of(pin).is_some_and(|bar| bar.wanted && y >= bar.top) {
        return None;
    }

    // The strip of chrome across the top of the window is the one the settings are asked for
    // from; everything under it is the media, and the menu there holds the rows that act on the
    // file rather than the rows that write a setting (see `PinMenuPage`).
    if y < pin.caption {
        return Some(PinMenuPage::Chrome);
    }

    // The text under the chrome: a right-click there is the page's own, with the window's rows
    // under its two commands rather than a menu of its own.
    if TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) {
        return Some(PinMenuPage::Text);
    }

    Some(PinMenuPage::Body)
}

/// What a right-click on a pinned window asks for: its menu on the page the press is on,
/// or one of the loop's own commands — a walk, or the maximize toggle — asked by the
/// `QoL` right-click navigation (see `Pin Mode -> QoL`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum PinRightClickAnswer {
    /// The window's own menu, on this page of it.
    Menu(PinMenuPage),
    /// A command for the loop, asked the way a caption button asks for one.
    Command(PinCommand),
}

/// The zone of the frame a point `x` of a window `width` wide is in, as the command a
/// plain right-click there asks for under the `QoL` switch: the left ninth walks back,
/// the right ninth walks on, and the middle toggles between maximized and the box
/// before it.
///
/// A ninth apiece, as the image viewer this gesture comes from divides its own frame:
/// wide enough to aim at on a pin of any size, and narrow enough that the middle — the
/// press a hand makes most often, on the picture itself — is most of the frame. The
/// walk is `PreviousFile`/`NextFile` and not the arrow keys' pair, because a press on
/// the chrome is the folder's whatever the pin holds, as a chevron's is.
pub(super) fn pin_right_click_zone(x: i32, width: i32) -> PinCommand {
    let side = width.max(0) / 9;
    if side > 0 && x < side {
        PinCommand::PreviousFile
    } else if side > 0 && x > width - side {
        PinCommand::NextFile
    } else {
        PinCommand::Maximize
    }
}

/// What a right-click at `(x, y)` of a pinned window `width` wide asks for, from whether
/// `Ctrl` is held and whether the `QoL` switch (`pin_ctrl_right_click_menu`) is on.
///
/// **Off, and with `Ctrl` held, it is today's answer**: the menu on the page the press
/// is on, and nothing at all on a transport bar (see `pin_right_click_page`).
///
/// **On, a plain right-click navigates — except where the press is the chrome's or
/// the page's own**, and neither is navigation's: a caption strip asks for its menu
/// whatever the switch says, a sound's card asks for its menu on every row — the
/// card is all controls (title, seek bar, buttons, and the playlist band under it
/// whose rows a right-click names for the menu), so there is no row of it that is
/// the picture's to walk from — and a pinned page of text asks for its own menu
/// (Select All / Copy / Find) wherever in the text the press lands, as an editor's
/// right-click does. A model's picture never reaches here at all: the window
/// procedure hands that band to the model viewer first, switch or no switch (see
/// `pin_band_is_the_models`). A document's band navigates only while what stands in it is
/// one page this app drew itself — a picture, a film above its transport bar, a raster:
/// a pin handed whole to Chromium's PDF viewer (`chromium_draws`: Full Mode on and a
/// whole document resolved for the file) asks for its menu instead, wherever in the band
/// the press lands, because a document is worked in there and a right-click on it is the
/// menu's, as it is on the caption above it.
pub(super) fn pin_right_click_answer(
    x: i32,
    y: i32,
    width: i32,
    ctrl_down: bool,
    ctrl_right_click_menu: bool,
) -> Option<PinRightClickAnswer> {
    let page = pin_right_click_page(y)?;

    if !ctrl_right_click_menu || ctrl_down {
        return Some(PinRightClickAnswer::Menu(page));
    }

    // The `Chrome` page is a caption strip — or, whole and on every row, a sound's
    // card (see `pin_right_click_page`) — and the `Text` page is the text of a
    // pinned page: both are the window's and the page's own to answer, and neither
    // walks or maximizes from a right-click.
    if page != PinMenuPage::Body {
        return Some(PinRightClickAnswer::Menu(page));
    }

    // A `Body` press on a pin handed whole to the PDF viewer is the menu's too: the
    // viewer's own window takes the presses inside it, and the frame around it is this
    // window's — a right-click there walking or maximizing would take the document out
    // from under a reader who asked for its menu. A one-page raster navigates as it
    // always did: this pin in the page it draws itself, a Microsoft Office page, a comic's plate
    // and a whole conversion still owed all answer no here, because no viewer is handed
    // the file on any of those roads.
    let handed_to_the_viewer = current_media_type_try() == Some(MediaType::Pdf)
        && the_pinned_document_is_full()
        && pinned_path()
            .is_some_and(|path| crate::engines::pdf_viewer::viewer_pdf_for(&path).is_some());
    if handed_to_the_viewer {
        return Some(PinRightClickAnswer::Menu(page));
    }

    Some(PinRightClickAnswer::Command(pin_right_click_zone(x, width)))
}

/// Whether the card's menu is up: what an outside press is answered against
/// before anything the press would otherwise do (see `window_proc`).
pub(super) fn pin_menu_is_open() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.open))
        .unwrap_or(false)
}

/// Whether a point on the screen is on neither of the card's menu's panels:
/// what a press the menu's capture delivered from elsewhere is told apart by.
/// A captured press aimed at another app or the taskbar arrives here from a
/// place the menu holds nothing at, and answering it as a press on the card
/// would drag the window for a hand on another window.
///
/// It is asked of the panels rather than of the card's own box, because the
/// panels are no longer the card's: they are drawn in a window of their own
/// over the screen, and a hand on the card beside the menu has left the menu
/// exactly as a hand on another app has.
pub(super) fn pin_menu_point_is_outside(x: i32, y: i32) -> bool {
    let Some(paint) = pinned_menu_geometry() else {
        return false;
    };
    let on_a_row = pin_chrome::menu_row_at(&paint.popup, x, y).is_some()
        || paint
            .flyout
            .as_ref()
            .is_some_and(|flyout| pin_chrome::menu_row_at(&flyout.popup, x, y).is_some());
    !on_a_row
}

/// Put the card's menu away where it is up, answering whether it came down:
/// the whole menu goes — both panels — and the pointer with it, and the window
/// they were drawn in with them, while the
/// pin itself is left standing. A press that arrived from elsewhere is what
/// this answers; a repaint is owed where it did.
pub(super) unsafe fn close_pin_menu(hwnd: HWND) -> bool {
    let mut was_up = false;
    with_pin(|pin| {
        if pin.menu.open {
            was_up = true;
            pin.menu.open = false;
        }
    });
    if was_up {
        // The row the right-click named was the menu's mark on the band, and it goes with the menu:
        // a wash left standing over a row nothing is going to hand anywhere is a file marked for a
        // panel that is no longer there (see `pin_playlist::forget_the_row_a_menu_named`).
        pin_playlist::forget_the_row_a_menu_named();
        release_pin_capture(hwnd);
        render_layered_preview(hwnd);
        render_pin_menu();
    }
    was_up
}

/// Take the ask the Explorer hook left for a press that landed on another window and put the
/// card's menu away where it is up, answering whether it came down — a repaint is owed where
/// it did. It is the preview loop's own read of the ask, taken on its tick (see
/// `PIN_MENU_DISMISS_REQUESTED`), and only the menu goes: the pin itself is left standing,
/// which is what a press on another window means here (see
/// `requests::request_pin_menu_dismiss`).
///
/// The bubble's own menu goes the same way and from the same ask, because with the pin's
/// window hidden the bubble is the pin's own window: a press the hook read was outside the
/// bubble's as surely as it was outside the card's (see `bubble_window_is_at` and
/// `close_pin_bubble_menu`).
///
/// The window the card's menu was drawn in goes with it, because a panel nothing will ever
/// paint again is a window the desktop keeps for nothing (see `render_pin_menu`).
pub(super) fn take_pin_menu_dismiss() -> bool {
    let asked = PIN_MENU_DISMISS_REQUESTED.swap(false, Ordering::AcqRel);
    if !asked {
        return false;
    }

    let mut was_up = false;
    with_pin(|pin| {
        if pin.menu.open {
            was_up = true;
            pin.menu.open = false;
        }
    });
    if was_up {
        // The row the menu named is given up with it, here as well as in `close_pin_menu`: the mark
        // is the panel's, and a panel the hook's own ask has put away leaves nothing behind it. The
        // paint that carries it off is the caller's — the ask answers `true` for it, and the tick that
        // took the ask repaints the pin (see `pin_playlist::forget_the_row_a_menu_named`).
        pin_playlist::forget_the_row_a_menu_named();
    }
    let bubble_was_up = unsafe { close_pin_bubble_menu() };
    unsafe { render_pin_menu() };

    // The ask being taken, as this side of the seam sees it: the
    // flag's value before the swap, and whether a menu was up to
    // put away. The hook's side of the same ask is the trace its
    // pinned tick writes (see `note_pin_click!`).
    crate::app::seam::note_a_pin_click(format!(
        "DISMISS taken  asked {}  menu_up {}",
        asked as u8,
        (was_up || bubble_was_up) as u8,
    ));

    was_up || bubble_was_up
}
