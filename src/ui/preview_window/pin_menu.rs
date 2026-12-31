//! Right-click menu of a pinned window: state, row tables and press dispatch.
//!
//! Two row sets, both painted by `pin_chrome::menu` in the app's own layered menu window
//! (`src/ui/preview_window/pin_menu_window.rs::render_pin_menu`), not by the Shell's menu:
//! a sound card (`pin_shows_an_audio_card`) uses `PIN_MENU_ROWS` with the `END_OF_FILE_CHOICES` /
//! `SEEK_CHOICES` flyouts; every other pin uses `bubble_menu_rows` (shared with the bubble menu)
//! plus the page's own rows (`Text`, `CaptionText`, `InfoPanel`). Rows read/write the same
//! `CONFIG` fields as the tray's `Preview Settings` submenus; walk, playback and exit rows
//! navigate through the `PinCommand` queue (`ask_pin`).

use super::*;

/// One-shot flag: a press landed inside the pin's own menu (card popup/flyout or bubble menu).
///
/// CONTRACT: set on any press inside a menu panel rect (`pinned_menu_press`) or on a bubble-menu
/// row hit (`pin_bubble::bubble_menu_press`), taken once on read by the Explorer hook
/// (`src/shell/explorer_hook/pin_watch.rs` -> `take_pin_menu_pressed` ->
/// `src/app/seam.rs::take_a_pin_flag`), so a menu press is not read as an outside press lowering
/// the preview behind Explorer. Field: `src/app/seam.rs::PIN_MENU_PRESSED`.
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

/// Card menu state: `open`, the page it was asked for, and which door flyout is up.
///
/// Window/pin state, not `CONFIG`: `open` and the flyout flags are transient pointer state
/// settled by `refresh_pin_menu`, `card_menu_press` and `close_pin_menu`; at most one flyout
/// flag is true.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct PinMenu {
    /// Whether the panel is up.
    pub(super) open: bool,
    /// Page requested by the right-click (`PinMenuPage`); resolved against the media at paint and
    /// press by `PinMenuPage::over` (a walk can change what the panel holds without closing it).
    pub(super) page: PinMenuPage,
    /// Whether the End of File flyout is up beside the panel. At most one of the three flyout
    /// flags is true (`refresh_pin_menu`, `card_menu_press`).
    pub(super) end_of_file: bool,
    /// Whether the Hover Seek flyout is up beside the panel.
    pub(super) hover_seek: bool,
    /// Whether the Pin Mode Seek flyout is up beside the panel.
    pub(super) pin_mode_seek: bool,
    /// Hand-off armed by a press on one of the three file rows (`OpenInDefaultApp`,
    /// `OpenWithList`, `OpenPath`), made on release: each raises a window under the hand, which
    /// would otherwise take the release as its own click (`pin_menu_hand_off_release`).
    pub(super) hand_off: Option<PinMenuHandOff>,
    /// Screen px of the right-click that opened the panel: requested panel top-left, clamped into
    /// the display work area by `pinned_menu_paint` (`pin_chrome::menu_popup_from_point`).
    pub(super) point: (i32, i32),
    /// Painted row index of the main panel under the pointer (`pin_chrome::menu_row_at`:
    /// includes page-own rows and rule bands), or None off rows; drives wash and door timers.
    pub(super) hover_main: Option<usize>,
    /// Painted row index of the flyout under the pointer, for its wash.
    pub(super) hover_flyout: Option<usize>,
    /// Start of the hover timer on the End of File door row; cleared on leave so a passing hand
    /// opens nothing (`refresh_pin_menu`, `PIN_MENU_HOVER_DELAY`).
    pub(super) end_of_file_since: Option<Instant>,
    /// Start of the hover timer on the Hover Seek door row; cleared on leave so a passing hand
    /// opens nothing (`refresh_pin_menu`, `PIN_MENU_HOVER_DELAY`).
    pub(super) hover_seek_since: Option<Instant>,
    /// Start of the hover timer on the Pin Mode Seek door row; cleared on leave so a passing hand
    /// opens nothing (`refresh_pin_menu`, `PIN_MENU_HOVER_DELAY`).
    pub(super) pin_mode_seek_since: Option<Instant>,
}

/// Hand-off armed on a press and made on release (`pin_menu_hand_off_release`); all three raise a
/// window under the hand, hence release-gated.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum PinMenuHandOff {
    /// Open the file in the system default app (`open_path_with_default_app`); pin then ends.
    DefaultApp,
    /// Show the Shell's `Open With...` dialog (`show_open_with_dialog`); pin then ends.
    OpenWithList,
    /// Reveal the file selected in its folder (Explorer `Show in folder`;
    /// `SHOpenFolderAndSelectItems` on a worker thread, `reveal_in_explorer`); the pin stays up.
    OpenPath,
}

/// Page of the menu a right-click asks for: which rows are built and answered. `over` re-resolves
/// it against the media kind at paint and press; `settings`/`own_rows` derive the row set.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) enum PinMenuPage {
    /// Window's own rows, settings included: a non-card caption strip or anywhere on a sound card
    /// (`pin_right_click_page`).
    #[default]
    Chrome,
    /// Caption's written line (name or detail text): `CAPTION_COPY_ROWS` (path, filename, details,
    /// rule) above the window's rows.
    CaptionText,
    /// Non-card media area: the window's rows with `settings` false (playback, walk, exits), never
    /// a setting row.
    Body,
    /// Pinned text/archive/peazip page: `TEXT_MENU_ROWS` (`Select All`, `Copy`, `Find`, `Find Next`,
    /// rule) above the window's rows.
    Text,
    /// Persistent `Info Panel` (`pin_info_panel::show_panel_menu`): `INFO_PANEL_MENU_ROWS`
    /// (`Copy Details`, rule) above the window's rows.
    InfoPanel,
}

impl PinMenuPage {
    /// Resolve the requested page against the media `kind`: `Text` survives only over
    /// `Some(Text | Archive | Peazip)` and otherwise falls to `Body` (a walk off a text page drops
    /// its commands); `CaptionText`, `InfoPanel`, `Chrome`, `Body` are kept. Paint and press call
    /// this with `current_media_type()` (`pinned_menu_paint`, `pinned_menu_press`,
    /// `shared_menu_press`).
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

    /// Whether this page includes the setting rows: true for `Chrome`, `CaptionText`, `InfoPanel`;
    /// false for `Body` and `Text` (passed to `bubble_menu_rows` as `settings`).
    fn settings(self) -> bool {
        matches!(
            self,
            PinMenuPage::Chrome | PinMenuPage::CaptionText | PinMenuPage::InfoPanel
        )
    }

    /// Page-own rows prepended above the shared/bubble rows: `0` for `Chrome`/`Body`, else the
    /// `CAPTION_COPY_ROWS`/`TEXT_MENU_ROWS`/`INFO_PANEL_MENU_ROWS` length. Callers subtract it from
    /// a painted row index before indexing the shared rows (`shared_menu_press`, `card_menu_press`).
    fn own_rows(self) -> usize {
        match self {
            PinMenuPage::Chrome | PinMenuPage::Body => 0,
            PinMenuPage::CaptionText => CAPTION_COPY_ROWS.len(),
            PinMenuPage::Text => TEXT_MENU_ROWS.len(),
            PinMenuPage::InfoPanel => INFO_PANEL_MENU_ROWS.len(),
        }
    }
}

/// Owned snapshot a repaint draws the card menu from: panel placement, rows, hover and flyout.
/// Value, not borrow: `PIN_STATE` is dropped before paint (same rule as `PinnedPaint` in
/// `src/ui/preview_window/paint.rs`).
pub(super) struct PinMenuPaint {
    pub(super) popup: pin_chrome::MenuPopup,
    pub(super) rows: Vec<pin_chrome::MenuRow>,
    /// Painted main-panel row index under the pointer, for its wash.
    pub(super) hover: Option<usize>,
    /// Open door-row flyout: panel beside `popup` (top at the hang row's band top, clamped into
    /// the work area), its rows and hover. `popup` is the main panel as
    /// `pin_chrome::menu_flyout_from_menu` leaves it (only its split branch moves/narrows it).
    pub(super) flyout: Option<PinMenuFlyout>,
    /// Pin/card DPI used by both layout and paint (`pin.dpi`); `pin_chrome::menu_panel_sizes` and
    /// `pin_menu_window::render_pin_menu` derive the same scale from it.
    pub(super) dpi: u32,
}

/// Flyout half of `PinMenuPaint`: flyout panel placement, painted rows and hover row; owned value
/// for the same lock reason.
pub(super) struct PinMenuFlyout {
    pub(super) popup: pin_chrome::MenuPopup,
    pub(super) rows: Vec<pin_chrome::MenuRow>,
    /// Painted flyout row index under the pointer, for its wash.
    pub(super) hover: Option<usize>,
}

/// Commands of a pinned text/archive/peazip page's own menu page (`PinMenuPage::Text`), above the
/// shared rows. All four are pinned-only: there is no hover text menu (hover text previews are
/// look-only, and `src/ui/preview_window/text_selection.rs` keeps no popup menu of its own).
#[derive(Clone, Copy, PartialEq, Eq)]
enum TextMenuRow {
    /// Select the whole document (`select_all_text_preview`).
    SelectAll,
    /// Copy the selection, or the whole document when nothing is selected (`copy_text_preview`).
    Copy,
    /// Find bar (`text_find::open_text_find`): opens it, or refocuses an open one; seeds the page
    /// selection when present, else selects the held query.
    Find,
    /// Next match: with the bar up, queues `FindEdit::Step(1)` (`text_find::note`, applied by
    /// `text_find::settle`); otherwise finds the next occurrence of the page selection and selects
    /// and scrolls to it (`find_next_in_text_preview`).
    FindNext,
    /// Rule between the page's commands and the shared rows under them.
    Separator,
}

/// `PinMenuPage::Text` own rows in panel order: four commands then the rule; its len is what
/// `own_rows` subtracts from painted indices before indexing the shared rows.
const TEXT_MENU_ROWS: [TextMenuRow; 5] = [
    TextMenuRow::SelectAll,
    TextMenuRow::Copy,
    TextMenuRow::Find,
    TextMenuRow::FindNext,
    TextMenuRow::Separator,
];

impl TextMenuRow {
    /// i18n label from `pin.menu.*`; empty for `Separator`.
    fn label(self) -> String {
        match self {
            TextMenuRow::SelectAll => crate::lang::tr!("pin.menu.select_all"),
            TextMenuRow::Copy => crate::lang::tr!("pin.menu.copy"),
            TextMenuRow::Find => crate::lang::tr!("pin.menu.find"),
            TextMenuRow::FindNext => crate::lang::tr!("pin.menu.find_next"),
            TextMenuRow::Separator => String::new(),
        }
    }

    /// `Separator` -> `MenuMark::Separator`; commands -> `MenuMark::None`.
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

/// Painted rows for `PinMenuPage::Text` (`TEXT_MENU_ROWS`); no row is ever disabled.
fn text_menu_rows() -> Vec<pin_chrome::MenuRow> {
    TEXT_MENU_ROWS
        .iter()
        .map(|row| pin_chrome::MenuRow {
            label: row.label(),
            mark: row.mark(),
            // Never disabled: text commands have no detach/mode condition; one with nothing to
            // copy still closes the panel.
            disabled: false,
        })
        .collect()
}

/// Press on a `PinMenuPage::Text` row; returns panel-stays-up: `true` only for `Separator` (no-op
/// that keeps the panel open); every command returns `false` (panel closes), even when `Copy`
/// has nothing to put on the clipboard.
unsafe fn text_menu_row_press(hwnd: HWND, row: TextMenuRow) -> bool {
    match row {
        TextMenuRow::SelectAll => select_all_text_preview(hwnd),
        TextMenuRow::Copy => {
            copy_text_preview(hwnd);
        }
        // `open_text_find` only edits the find state (it may queue `SearchAgain`); `settle` runs
        // the queued edits in this press (the loop also calls `text_find::settle` each tick), so
        // the search lands in the press's repaint.
        TextMenuRow::Find => {
            text_find::open_text_find();
            text_find::settle(hwnd);
        }
        TextMenuRow::FindNext => find_next_in_text_preview(hwnd),
        TextMenuRow::Separator => return true,
    }

    false
}

/// Copy rows placed above a pinned window's own rows: `CAPTION_COPY_ROWS` (path, filename, details,
/// rule) for `PinMenuPage::CaptionText`, `INFO_PANEL_MENU_ROWS` (details, rule) for
/// `PinMenuPage::InfoPanel`. The trailing rule separates them from the window's rows.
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

/// `PinMenuPage::InfoPanel` own rows above the pin's shared rows.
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

/// Painted copy rows for `rows`; `Copy Details` gets `disabled` (faded paint, press handled by
/// `copy_details_row_press`) when `detail` is empty.
fn copy_menu_rows(rows: &[CopyMenuRow], detail: &str) -> Vec<pin_chrome::MenuRow> {
    rows.iter()
        .map(|row| pin_chrome::MenuRow {
            label: row.label(),
            mark: row.mark(),
            disabled: matches!(row, CopyMenuRow::CopyDetails) && detail.is_empty(),
        })
        .collect()
}

/// Caption written-line rows: `CAPTION_COPY_ROWS` with `detail = pin.info.detail_in(current_pin_info_mode())`;
/// `Copy Details` fades when detail is empty (`FilenameOnly` or nothing captured in the pin info).
fn caption_copy_menu_rows(pin: &PinnedPreview) -> Vec<pin_chrome::MenuRow> {
    let detail = pin.info.detail_in(current_pin_info_mode());
    copy_menu_rows(&CAPTION_COPY_ROWS, &detail)
}

/// Info Panel rows: `INFO_PANEL_MENU_ROWS` with `detail = pin_info_panel::details_for(pin)`
/// (empty/faded when the persistent panel mode is inactive or there are no facts).
fn info_panel_menu_rows(pin: &PinnedPreview) -> Vec<pin_chrome::MenuRow> {
    let detail = pin_info_panel::details_for(pin);
    copy_menu_rows(&INFO_PANEL_MENU_ROWS, &detail)
}

/// Explorer `Copy as path` spelling: `plain_path` (strips the `\\?\` verbatim prefix;
/// `src/paths.rs::plain_path`) wrapped in double quotes so a name with spaces stays one name.
pub(super) fn caption_copy_path(path: &Path) -> String {
    format!("\"{}\"", plain_path(path))
}

/// Put `details` on the clipboard; CONTRACT: empty -> `false` (clipboard untouched). Non-empty ->
/// attempts `write_clipboard_text` and returns `true` even if that clipboard write fails.
pub(super) unsafe fn copy_details_text(hwnd: HWND, details: &str) -> bool {
    if details.is_empty() {
        return false;
    }
    let _ = unsafe { write_clipboard_text(hwnd, details) };
    true
}

/// Press on a `Copy Details` row; returns panel-stays-up (`!copy_details_text`): non-empty detail
/// copies and closes (`false`); empty/faded detail leaves the panel open (`true`).
unsafe fn copy_details_row_press(hwnd: HWND, details: &str) -> bool {
    !unsafe { copy_details_text(hwnd, details) }
}

/// Press on a `CAPTION_COPY_ROWS` row; returns panel-stays-up. `Separator` -> `true`.
/// `CopyPath`/`CopyFilename` copy `open_pinned_row()` (no-op if None; clipboard write errors
/// ignored) and return `false`. `CopyDetails` -> `copy_details_row_press` (closes when non-empty).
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

/// Press on an `INFO_PANEL_MENU_ROWS` row; returns panel-stays-up. `CopyDetails` ->
/// `panel_details_text()` through `copy_details_row_press`; any other row (the rule) -> `true`.
unsafe fn info_panel_menu_row_press(hwnd: HWND, row: CopyMenuRow) -> bool {
    match row {
        CopyMenuRow::CopyDetails => {
            let detail = pin_info_panel::panel_details_text();
            unsafe { copy_details_row_press(hwnd, &detail) }
        }
        _ => true,
    }
}

/// Hover rest on a door row before its flyout opens (`refresh_pin_menu`). UNIT: milliseconds,
/// 150 ms.
const PIN_MENU_HOVER_DELAY: Duration = Duration::from_millis(150);

/// Pinned sound start positions in flyout order; mirrors the tray's private
/// `src/shell/tray/ids.rs::AUDIO_SEEK_CHOICES` (same four values and order) for
/// `Preview Settings -> Audio -> Seek` and `... -> Pin Mode -> Seek`.
const SEEK_CHOICES: [AudioSeek; 4] = [
    AudioSeek::Remember,
    AudioSeek::Start,
    AudioSeek::Middle,
    AudioSeek::Random,
];

/// Labels for `SEEK_CHOICES` from `tray.audio_seek.*` (same words as
/// `src/shell/tray/submenus.rs::audio_seek_label` / `pin_mode_audio_seek_label`, minus their
/// `(Default)` suffix); the card's flyout marks the in-force choice with `MenuMark::Bullet`.
fn seek_choice_label(choice: AudioSeek) -> String {
    match choice {
        AudioSeek::Remember => crate::lang::tr!("tray.audio_seek.remember"),
        AudioSeek::Start => crate::lang::tr!("tray.audio_seek.start"),
        AudioSeek::Middle => crate::lang::tr!("tray.audio_seek.middle"),
        AudioSeek::Random => crate::lang::tr!("tray.audio_seek.random"),
    }
}

/// Named row of the sound card's menu (`PIN_MENU_ROWS`); press, hover and flyout all match on the
/// variant, so inserting a row does not shift indices (`row_of` resolves the painted index).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum PinMenuRow {
    /// Toggle the playlist band under the card (`pin_playlist::toggle`); session-wide state, so
    /// the next sound pin comes up with it as left. Check mark = `pin_playlist::the_band_is_open`.
    /// Stands above the first rule because it is a window band, not a play setting.
    Playlist,
    /// Collapse into the desktop bubble centred on the press point (`MinimizeToAt(Bubble, (x, y))`).
    ToBubble,
    /// Detach this window from the pin model into a standalone window of this process; tray pin
    /// facts are cleared and the tray spawns a replacement hover viewer
    /// (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`, `crate::app::detach`).
    /// Drawn disabled once already detached (`menu_rows`).
    Detach,
    /// Collapse into the app's taskbar stand-in, anchored on the minimize button (`PinCommand::MinimizeTo(Taskbar)`).
    ToTaskbar,
    /// End the pin (`PinCommand::Close`).
    Close,
    /// Rule between row groups; `PIN_MENU_ROWS` places four (after `Playlist`, `Close`,
    /// `PreviousFile`, `PinModeSeek`). Press is a no-op that keeps the panel up (`card_menu_press`).
    Separator,
    /// Toggle playback: press queues `PinCommand::TogglePlayback` (same effect as the card's Play
    /// button and Space in the window when not bound as the pin key). Label names the action:
    /// `Pause` while `a_sound_is_playing`, else `Play`.
    Pause,
    /// Walk to the next file: `PinCommand::NextFile` (always-walk, like caption chevrons and the
    /// sound card's arrow), not the caret-aware `PinCommand::Next`.
    NextFile,
    /// Walk to the previous file: `PinCommand::PreviousFile` (always-walk), not `PinCommand::Previous`.
    PreviousFile,
    /// Check row for `pin_mode_audio_shuffle` (`pin_audio_shuffle`): press toggles the setting and
    /// re-asks the walk when the band is open (`toggle_pin_audio_shuffle`), keeping the panel up.
    Shuffle,
    /// Door to the End of File flyout (`END_OF_FILE_CHOICES`); press opens it (`card_menu_press`).
    EndOfFile,
    /// Door to the Hover Seek flyout (`SEEK_CHOICES` read with `hover_audio_seek`).
    HoverSeek,
    /// Door to the Pin Mode Seek flyout (`SEEK_CHOICES` read with `pin_mode_audio_seek`).
    PinModeSeek,
    /// Arm `PinMenuHandOff::DefaultApp` for release: open in the system default app, the caption's
    /// `Open With` road (`CaptionButton::OpenWith` -> `open_path_with_default_app`).
    OpenInDefaultApp,
    /// Arm `PinMenuHandOff::OpenWithList` for release: Shell `Open With...` dialog
    /// (`show_open_with_dialog`), same as caption `CaptionButton::OpenWithList`.
    OpenWithList,
    /// Arm `PinMenuHandOff::OpenPath` for release: Explorer opens the folder with the file
    /// selected (`reveal_in_explorer`, worker thread). The one hand-off row that hands nothing to
    /// another app and does not end the pin (no `note_pin_handed_off`/`request_pin_end`).
    OpenPath,
    /// Open the modal details card (`src/ui/details_card.rs::show`): general facts plus metadata
    /// sections enabled in the tray (`crate::formats::metadata::Settings::current()`); nested modal
    /// loop, then panel closes.
    Details,
}

/// Sound card's menu rows, top to bottom (20 entries, rules included): `Playlist` | rule |
/// `Detach`, `ToBubble`, `ToTaskbar`, `Close` | rule | `Pause`, `NextFile`, `PreviousFile` | rule |
/// `Shuffle`, `EndOfFile`, `HoverSeek`, `PinModeSeek` | rule | `OpenInDefaultApp`, `OpenWithList`,
/// `OpenPath`, `Details`.
///
/// Read on the sound-card path: `menu_rows` builds from it and `card_menu_press` indexes into
/// it; other pins build `bubble_menu_rows` instead (`pinned_menu_paint`). `Playlist` is card-only;
/// the three doors are the rows the hover timers watch and a press opens (`refresh_pin_menu`).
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
    /// i18n label (`pin.menu.*`), empty for `Separator`. `Pause` names the action: `Pause` while
    /// `playing`, else `Play` (same convention as `bubble_menu_row_label`).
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

    /// `Separator` -> Separator; three doors -> Door; `Shuffle`/`Playlist` -> Check of the live
    /// setting/band state (`pin_audio_shuffle`, `pin_playlist::the_band_is_open`); rest -> None.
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

/// Index of `row` in `PIN_MENU_ROWS` (rules included), or None; `refresh_pin_menu` and
/// `pinned_menu_paint` add the page's leading `own_rows` for the painted popup index.
fn row_of(row: PinMenuRow) -> Option<usize> {
    PIN_MENU_ROWS.iter().position(|held| *held == row)
}

/// Painted rows of the sound card's menu: `PIN_MENU_ROWS` mapped through `PinMenuRow::label` and
/// `PinMenuRow::mark`, rules included and indexed in place. Labels/marks read live state at build
/// time (`a_sound_is_playing`, `pin_audio_shuffle`, `pin_playlist::the_band_is_open`), so a change
/// in `CONFIG` or the band shows on the next paint.
///
/// `detached` (`crate::app::detach::is_detached`) disables only `PinMenuRow::Detach`
/// (`MenuRow::disabled`), keeping its row index aligned; the three file hand-off rows stay live.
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

/// End-of-file choices in flyout order; mirrors the tray's private
/// `src/shell/tray/ids.rs::PIN_END_OF_FILE_CHOICES` (same three values and order) for
/// `Preview Settings -> Video|Audio -> Pin Mode -> End of File`.
const END_OF_FILE_CHOICES: [PinEndOfFile; 3] = [
    PinEndOfFile::Pause,
    PinEndOfFile::Loop,
    PinEndOfFile::Continue,
];

/// Labels from `tray.end_of_file.*` (`Pause`, `Loop`, `Jump`), same words as
/// `src/shell/tray/submenus.rs::end_of_file_label` minus its `(Default)` suffix;
/// `end_of_file_rows` marks the in-force choice with `MenuMark::Bullet`.
fn end_of_file_choice_label(choice: PinEndOfFile) -> String {
    match choice {
        PinEndOfFile::Pause => crate::lang::tr!("tray.end_of_file.pause"),
        PinEndOfFile::Loop => crate::lang::tr!("tray.end_of_file.loop"),
        PinEndOfFile::Continue => crate::lang::tr!("tray.end_of_file.continue"),
    }
}

/// Painted rows of the End of File flyout: `END_OF_FILE_CHOICES` labels plus `Bullet` on
/// `pin_mode_audio_end_of_file()`; one radio group, no rule or switch, no row ever disabled.
/// Reads `CONFIG` at paint, so a change in `CONFIG` shows on the next paint.
pub(super) fn end_of_file_rows() -> Vec<pin_chrome::MenuRow> {
    let current = pin_mode_audio_end_of_file();
    END_OF_FILE_CHOICES
        .iter()
        .map(|choice| pin_chrome::MenuRow {
            label: end_of_file_choice_label(*choice),
            // Never disabled: flyout choices stay offered while the flyout is up.
            disabled: false,
            mark: if *choice == current {
                pin_chrome::MenuMark::Bullet
            } else {
                pin_chrome::MenuMark::None
            },
        })
        .collect()
}

/// Shared builder for both seek flyouts: `SEEK_CHOICES` labels, `Bullet` on `current`, never
/// disabled.
fn seek_choice_rows(current: AudioSeek) -> Vec<pin_chrome::MenuRow> {
    SEEK_CHOICES
        .iter()
        .map(|choice| pin_chrome::MenuRow {
            label: seek_choice_label(*choice),
            // Never disabled: flyout choices stay offered while the flyout is up.
            disabled: false,
            mark: if *choice == current {
                pin_chrome::MenuMark::Bullet
            } else {
                pin_chrome::MenuMark::None
            },
        })
        .collect()
}

/// Rows for the Hover Seek flyout: `SEEK_CHOICES` with `Bullet` on `hover_audio_seek()`.
pub(super) fn hover_seek_rows() -> Vec<pin_chrome::MenuRow> {
    seek_choice_rows(hover_audio_seek())
}

/// Rows for the Pin Mode Seek flyout: `SEEK_CHOICES` with `Bullet` on `pin_mode_audio_seek()`.
pub(super) fn pin_mode_seek_rows() -> Vec<pin_chrome::MenuRow> {
    seek_choice_rows(pin_mode_audio_seek())
}

/// Current hover start position (`CONFIG.audio_seek`), `DEFAULT_AUDIO_SEEK` on a poisoned lock.
fn hover_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.audio_seek)
        .unwrap_or(DEFAULT_AUDIO_SEEK)
}

/// Write `CONFIG.audio_seek` under the `CONFIG` lock and `save()`; bypasses `commit_config` (no
/// generation bump or `ConfigChanged` notification). No-op on a poisoned lock.
fn set_hover_audio_seek(seek: AudioSeek) {
    if let Ok(mut config) = CONFIG.lock() {
        config.audio_seek = seek;
        config.save();
    }
}

/// Current pinned start position (`CONFIG.pin_mode_audio_seek`), `DEFAULT_PIN_MODE_AUDIO_SEEK` on poison.
fn pin_mode_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_seek)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_SEEK)
}

/// Current pinned end-of-file setting (`CONFIG.pin_mode_audio_end_of_file`), falling back to
/// `DEFAULT_PIN_MODE_AUDIO_END_OF_FILE` on a poisoned lock so the flyout always has a choice.
fn pin_mode_audio_end_of_file() -> PinEndOfFile {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_end_of_file)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_END_OF_FILE)
}

/// Current `CONFIG.pin_mode_audio_shuffle`, `DEFAULT_PIN_MODE_AUDIO_SHUFFLE` on a poisoned lock.
fn pin_audio_shuffle() -> bool {
    CONFIG
        .lock()
        .ok()
        .map(|config| config.pin_mode_audio_shuffle)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_SHUFFLE)
}

/// Write `CONFIG.pin_mode_audio_end_of_file` under the `CONFIG` lock and `save()`; bypasses
/// `commit_config` (no generation bump or `ConfigChanged` notification). No-op on a poisoned lock.
fn set_pin_audio_end_of_file(end_of_file: PinEndOfFile) {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_end_of_file = end_of_file;
        config.save();
    }
}

/// Flip `CONFIG.pin_mode_audio_shuffle` under the `CONFIG` lock and `save()` (bypasses
/// `commit_config`); while the playlist band is open, send `PreviewMessage::PinWalkAgain` (same
/// message `pin_playlist::toggle` sends, handled on the loop by
/// `src/ui/preview_window/pin_walk.rs::ask_the_walk_again`).
/// WHY: the band's rows/walk were built for the old shuffle value, and `answer_pin_job` treats a
/// session whose `shuffle` differs as a fresh playlist; without the re-ask the next `Next` would
/// spawn an order the band is not drawing.
fn toggle_pin_audio_shuffle() {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_shuffle = !config.pin_mode_audio_shuffle;
        config.save();
    }

    if pin_playlist::the_band_is_open() {
        send_preview(PreviewMessage::PinWalkAgain);
    }
}

/// Write `CONFIG.pin_mode_audio_seek` under the `CONFIG` lock and `save()`; bypasses `commit_config`
/// (no generation bump or `ConfigChanged` notification). No-op on a poisoned lock.
fn set_pin_mode_audio_seek(seek: AudioSeek) {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_mode_audio_seek = seek;
        config.save();
    }
}

/// Whether the standing pin's card menu is open and the pin not collapsed; false with no pin.
/// Predicate: `pin.menu.open && !pin.collapsed`. Passed to `player_order`
/// (`src/ui/preview_window/video_playback.rs::player_order`) so a film's raise is held off while
/// the panel's own layered window floats over it; sibling of `pin_volume_open`
/// (`src/ui/preview_window/pin_chrome_layout.rs::pin_volume_open`).
pub(super) fn pin_menu_open() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.open && !pin.collapsed))
        .unwrap_or(false)
}

/// Card menu placement + rows while `pin.menu.open`, else None. Single source for paint
/// (`render_pin_menu`), press hit-testing (`pinned_menu_press`) and the outside test
/// (`pin_menu_point_is_outside`), so all see the same panel; owned value, pin lock dropped on
/// return (sibling: `pinned_volume_geometry` in `src/ui/preview_window/pin_input.rs`).
pub(super) fn pinned_menu_geometry() -> Option<PinMenuPaint> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    pin.menu.open.then(|| pinned_menu_paint(pin))
}

/// Build `PinMenuPaint` for `pin` (callers hold `PIN_STATE`, hence `&PinnedPreview`): resolves the
/// page via `PinMenuPage::over(current_media_type())`, builds page-own + card/bubble rows, the
/// single open flyout, and places the panels in the work area of `pin.menu.point`.
fn pinned_menu_paint(pin: &PinnedPreview) -> PinMenuPaint {
    // Row set: sound card -> optional `InfoPanel` copy rows + `menu_rows(detached)`; other kinds ->
    // page-own rows (`Text`/`CaptionText`/`InfoPanel`) + `bubble_menu_chrome_rows` shared with the
    // bubble menu. `page` is re-resolved against `kind` here, as `pinned_menu_press` and
    // `shared_menu_press` also do.
    let card = pin_shows_an_audio_card(pin);
    let kind = current_media_type();
    let page = pin.menu.page.over(kind);
    // Detached window: `detached` disables `Detach` in both row sets (`menu_rows`,
    // `bubble_menu_chrome_rows`).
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
        // Page-own rows above the shared bubble rows: `TEXT_MENU_ROWS` (Select All, Copy, Find,
        // Find Next, rule) for `Text`, copy rows for `CaptionText`/`InfoPanel`, none for others.
        let mut rows = match page {
            PinMenuPage::Text => text_menu_rows(),
            PinMenuPage::CaptionText => caption_copy_menu_rows(pin),
            PinMenuPage::InfoPanel => info_panel_menu_rows(pin),
            PinMenuPage::Chrome | PinMenuPage::Body => Vec::new(),
        };
        rows.extend(bubble_menu_chrome_rows(
            kind,
            pin_media_is_playing(pin),
            // `standing = true`: pinned window keeps `Maximize`, `ToBubble`, and `FullMode` on
            // document kinds; a bubble menu has none of those.
            true,
            // `settings`: true only for `Chrome`/`CaptionText`/`InfoPanel` (`PinMenuPage::settings`).
            page.settings(),
            // `maximized`: `pin.restore.is_some()` selects the `Restore` label
            // (`bubble_menu_row_label`).
            pin.restore.is_some(),
            // `detached`: disables the `Detach` row, same as the card's `menu_rows`.
            detached,
        ));
        rows
    };
    // At most one flyout flag is true (`refresh_pin_menu`, `card_menu_press`); flyouts exist only
    // on a sound card, priority End of File -> Hover Seek -> Pin Mode Seek.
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
    // Painted index of the door row the flyout hangs from: `row_of` plus the leading `own_rows`
    // when a card's `InfoPanel` page prepends `INFO_PANEL_MENU_ROWS`; anchors `menu_flyout_from_menu`.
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
    // Placement is in the display work area of the click point, not inside the card: `point` is
    // work-area-relative (`menu_popup_from_point` clamps to it), and `menu_popup_shifted` adds
    // `screen.left/top` so panels end in screen px, the space presses are answered in. A menu
    // taller than the card keeps every row; hosting window: `pin_menu_window`.
    let screen = work_area_at(pin.menu.point.0, pin.menu.point.1);
    let point = (
        pin.menu.point.0 - screen.left,
        pin.menu.point.1 - screen.top,
    );
    let width = screen.right - screen.left;
    let height = screen.bottom - screen.top;

    // ORDER: with a flyout up, `pin_chrome::menu_flyout_from_menu` places both panels together in
    // the work-area box (`point` is work-area-relative); only its split branch moves/narrows the
    // main panel (`src/text/pin_chrome/menu.rs::menu_flyout_tier`). With no flyout up,
    // `menu_popup_from_point`
    // alone asks the same tier for the door arrow, so a door row points where its flyout will open.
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

/// Tick poll of the card's menu pointer state; returns whether any menu state changed (repaint owed).
///
/// Settles the pointer-driven state only: `hover_main`/`hover_flyout` (washes), the three
/// `*_since` door rest timers, and whether an open flyout is still wanted. A door's timer starts
/// on entry and clears on leave, so crossing a door opens nothing; a flyout stays up while the
/// pointer is on its door row, in the gap between panels (`pin_chrome::menu_flyout_gap_holds`),
/// or on one of the flyout's rows, and closes when the pointer is on another row, a pad, or off the
/// menu.
/// INVARIANT: at most one flyout is up; a rested door wins and clears the other two flags.
///
/// UNIT: `cursor` is screen px (`None` clears hover/timers and closes flyouts), matching the
/// panels' screen-space boxes in `PinMenuPaint` (`pinned_menu_paint`); panels live in their own
/// window over the screen, not inside the card (`pin_menu_window`).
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

    // Timed doors: named rows (`row_of`) offset by the leading Info Panel rows a card's
    // `InfoPanel` page prepends (`INFO_PANEL_MENU_ROWS`), because `hover_main` indexes the painted
    // popup rows. All other rows (check, walk, exits, rules) have no hover timer.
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
    // `hang_row`: painted row index (`+ own_rows`) the open flyout hangs from, or None; anchors
    // the gap corridor (`pin_chrome::menu_flyout_gap_holds`).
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

    // Door timers: `Option<Instant>` first-enter time; None when the pointer is off the row, so a
    // crossing opens nothing and a rest of `PIN_MENU_HOVER_DELAY` opens the flyout.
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

    // Flyout retention: kept while the pointer is on its door row, on a row of the flyout
    // (`hover_flyout`), or in the gap corridor between panels (`menu_flyout_gap_holds`).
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
    // INVARIANT: at most one flyout is up. A rested door wins: its flag is kept and the other two
    // are cleared (`rested_*` branch below).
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

/// Press on a pinned window while its menu is up; returns whether the press was consumed.
///
/// CONTRACT: returns `false` only when no menu is open (`pinned_menu_geometry` None); while
/// open every press returns `true`, including a press outside both panels, which closes the menu.
///
/// Dispatch order: `InfoPanel` page own rows (`INFO_PANEL_MENU_ROWS`) -> `card_menu_press` when
/// `pin_shows_an_audio_card(pin)`, else `shared_menu_press`. `page` is
/// `pin.menu.page.over(current_media_type())`, the same page `pinned_menu_paint` used. A press
/// inside either panel rect (row or pad) sets `PIN_MENU_PRESSED` (`note_pin_menu_pressed`), so
/// the Explorer hook reads the press as the menu's (`src/app/seam.rs::PIN_MENU_PRESSED`).
///
/// Pointer capture is held while the menu is up (taken in `open_pin_menu`), so a click anywhere
/// on screen arrives here. On close, capture and the named playlist row are released here unless
/// a hand-off is armed (`hand_off` waits for `pin_menu_hand_off_release`); then
/// `render_layered_preview` and `render_pin_menu` repaint the pin and menu window.
///
/// UNIT: `(x, y)` screen px (`src/ui/preview_window/pin_input.rs::pinned_press_on` converts the
/// client press via `client_to_screen`), the panels' own coordinate space.
pub(super) unsafe fn pinned_menu_press(hwnd: HWND, x: i32, y: i32) -> bool {
    let Some(paint) = pinned_menu_geometry() else {
        return false;
    };

    // Card vs shared menu, and the page, come from the pin's own facts (`pin_shows_an_audio_card`)
    // rather than the media kind: the same predicate `pinned_menu_paint` used to build the rows.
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
        // Hand-off armed: keep capture (and the named row, below) until the release that makes it
        // (`pin_menu_hand_off_release`), not released with the panel.
        let hand_off_armed = pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.menu.hand_off.is_some()))
            .unwrap_or(false);
        with_pin(|pin| pin.menu.open = false);
        // Capture is released with the menu: a window still holding capture with no menu up
        // receives every desktop click instead of the window it was aimed at.
        //
        // GOTCHA: the named band row (read by `pin_playlist::the_file_a_menu_named`) is cleared
        // with the menu unless a hand-off is armed; the release that makes the hand-off reads the
        // row through `open_pinned_row`, so clearing it here would lose the file pressed. Every
        // other menu exit clears it (`pin_menu_hand_off_release`,
        // `pin_playlist::forget_the_row_a_menu_named`).
        if !hand_off_armed {
            pin_playlist::forget_the_row_a_menu_named();
            release_pin_capture(hwnd);
        }
    }
    render_layered_preview(hwnd);
    // `render_pin_menu` is state-driven: it hides the menu window when the menu closed, or
    // repaints it when a row kept the menu up (flyout opened, check toggled).
    render_pin_menu();

    true
}

/// Make the hand-off armed on press, on the release that follows it: launch the default app,
/// show the Shell's `Open With...` list, or reveal the file in Explorer (`PinMenuHandOff`).
///
/// WHY release and not press: each row raises a window under the hand; a window raised while the
/// button is still down receives the release as a click of its own (how `Open in Default App`
/// used to land in the started program, and `Open With...` came up with the release spent on it).
/// Release-activated like the caption buttons (`src/ui/preview_window/pin_input.rs::pinned_release`).
///
/// File is `open_pinned_row()`: the playlist row a right-click named when the band is open, else
/// the pinned file (`pin_playlist::the_file_a_menu_named`). `OpenPath` is the one row of the
/// three that leaves the pin standing - no `note_pin_handed_off`/`request_pin_end`; the sound
/// keeps playing while `reveal_in_explorer` opens the folder with the file selected.
///
/// CONTRACT: takes `pin.menu.hand_off`; returns false when none was armed. If armed:
/// `ReleaseCapture` always. With a path (`open_pinned_row()` Some): `OpenPath` clears the named
/// row, repaints and returns true; `DefaultApp`/`OpenWithList` launch, call
/// `note_pin_handed_off()` + `request_pin_end()` (same end ask as the caption
/// `OpenWith`/`OpenWithList` arms in `src/ui/preview_window/pin_input.rs`) and fall through to
/// clear the named row + repaint. No path: clears the named row + repaints, returns true. The
/// hand-off note makes the Explorer hook suspend previews until the next user input rather than
/// hover the program it started (`src/app/seam.rs::PIN_HANDED_OFF`).
pub(super) unsafe fn pin_menu_hand_off_release(hwnd: HWND) -> bool {
    let hand_off = pin_state().and_then(|mut pinned| pinned.pin_mut()?.menu.hand_off.take());
    let Some(hand_off) = hand_off else {
        return false;
    };

    let _ = ReleaseCapture();

    if let Some(path) = open_pinned_row() {
        match hand_off {
            PinMenuHandOff::DefaultApp => open_path_with_default_app(&path, hwnd),
            // `OpenWithList`: same two steps and carry thread as the caption `OpenWithList` arm
            // (`src/ui/preview_window/pin_input.rs`; `carry_open_with_to`).
            PinMenuHandOff::OpenWithList => {
                let before = open_with_snapshot();
                show_open_with_dialog(&path);
                if let Some(box_) = window_origin(hwnd) {
                    let at = (box_.0, box_.1, box_.0 + box_.2, box_.1 + box_.3);
                    std::thread::spawn(move || carry_open_with_to(at, before));
                }
            }
            // `OpenPath`: `reveal_in_explorer` spawns its own thread (`SHOpenFolderAndSelectItems`
            // reuses an open folder window and selects the file); pin stays up and playing - no
            // `note_pin_handed_off`/`request_pin_end` (capture was released above).
            PinMenuHandOff::OpenPath => {
                reveal_in_explorer(&path);
                // Named band row cleared here: the release was the last user of the file it stood
                // for (`pin_playlist::forget_the_row_a_menu_named`).
                pin_playlist::forget_the_row_a_menu_named();
                render_layered_preview(hwnd);
                return true;
            }
        }
        note_pin_handed_off();
        request_pin_end();
    }

    // Tail for `DefaultApp`/`OpenWithList` and the no-path fall-through: clear the named band row
    // and repaint the pin (`pin_playlist::forget_the_row_a_menu_named`).
    pin_playlist::forget_the_row_a_menu_named();
    render_layered_preview(hwnd);
    true
}

/// File the menu acts on: the playlist row a right-click named while the band is open and the
/// row is still shown (`pin_playlist::the_file_a_menu_named`), else the pinned file
/// (`pinned_path`).
///
/// CONTRACT: locks `THE_PLAYLIST` for the named row and then `PIN_STATE` (via `pinned_path`), not
/// nested; call with `PIN_STATE` unlocked. Called at press for caption copy rows and `Details`,
/// and at release for the
/// hand-off rows (`pin_menu_hand_off_release`).
pub(super) fn open_pinned_row() -> Option<PathBuf> {
    pin_playlist::the_file_a_menu_named().or_else(pinned_path)
}

/// Press on the card's own menu; returns whether the panel stays up.
///
/// Rows are `PIN_MENU_ROWS` after subtracting the page's leading own rows (`PinMenuPage::own_rows`);
/// flyout rows are checked only when no main row was hit. Returns `true` (panel stays up): door
/// rows (`EndOfFile`/`HoverSeek`/`PinModeSeek`: set that flyout flag, clear the other two),
/// `Shuffle` (`toggle_pin_audio_shuffle`), `Playlist` (`pin_playlist::toggle` then
/// `refresh_the_rows`), `Separator`, and `Detach` while `is_detached()` (disabled row no-op).
/// Returns `false` (whole menu closes): `ToBubble` (`MinimizeToAt(Bubble, (x, y))`), `ToTaskbar`
/// (`MinimizeTo(Taskbar)`), `Close` (`PinCommand::Close`), `Pause`/`NextFile`/`PreviousFile`
/// (`ask_pin`), `Detach` (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`), the
/// three file rows (arm `pin.menu.hand_off` for release), `Details`
/// (`src/ui/details_card.rs::show`), any flyout row (sets the choice in
/// `END_OF_FILE_CHOICES`/`SEEK_CHOICES`), and a press on no row (pad or outside both panels).
///
/// GOTCHA: flyouts carry no separator, so their row index is the choice index directly
/// (`pin_chrome::menu_row_at`).
unsafe fn card_menu_press(hwnd: HWND, paint: &PinMenuPaint, x: i32, y: i32) -> bool {
    // Main-panel row index -> `PIN_MENU_ROWS`: subtract the page's leading own rows
    // (`PinMenuPage::own_rows`); pad and outside both panels yield None (`menu_row_at`).
    let own_rows = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.page))
        .unwrap_or_default()
        .over(current_media_type())
        .own_rows();
    let pressed = pin_chrome::menu_row_at(&paint.popup, x, y)
        .and_then(|index| index.checked_sub(own_rows))
        .and_then(|index| PIN_MENU_ROWS.get(index).copied());

    match pressed {
        // Door: opens this flyout and clears the other two; panel stays up (the same flyout the
        // hover timer opens in `refresh_pin_menu`).
        Some(PinMenuRow::EndOfFile) => {
            with_pin(|pin| {
                pin.menu.end_of_file = true;
                pin.menu.hover_seek = false;
                pin.menu.pin_mode_seek = false;
            });
            true
        }
        // Door: opens the Hover Seek flyout; clears the other two.
        Some(PinMenuRow::HoverSeek) => {
            with_pin(|pin| {
                pin.menu.hover_seek = true;
                pin.menu.end_of_file = false;
                pin.menu.pin_mode_seek = false;
            });
            true
        }
        // Door: opens the Pin Mode Seek flyout; clears the other two.
        Some(PinMenuRow::PinModeSeek) => {
            with_pin(|pin| {
                pin.menu.pin_mode_seek = true;
                pin.menu.end_of_file = false;
                pin.menu.hover_seek = false;
            });
            true
        }
        // Check row: answers on the spot (`toggle_pin_audio_shuffle`, which also asks the walk
        // again while the band is open); panel stays up to show the new mark.
        Some(PinMenuRow::Shuffle) => {
            toggle_pin_audio_shuffle();
            true
        }
        // Band row: `pin_playlist::toggle` flips OPEN and asks for a walk/box repaint; panel stays
        // up to show the new check (same rule as `Shuffle`).
        Some(PinMenuRow::Playlist) => {
            with_pin(|pin| pin_playlist::toggle(pin));
            // ORDER: `refresh_the_rows` runs only after `with_pin` has dropped `PIN_STATE`; it
            // reads the pin's walk (`pin_state()`), so calling it inside `toggle` would deadlock.
            pin_playlist::refresh_the_rows();
            true
        }
        // Collapse to a bubble centred on the press point `(x, y)`, not the minimize button
        // (`collapse_pin_to_at`); menu closes with the card.
        Some(PinMenuRow::ToBubble) => {
            ask_pin(PinCommand::MinimizeToAt(PinMinimizeTo::Bubble, (x, y)));
            false
        }
        // Already detached (`is_detached()`; row drawn faded by `menu_rows`): no-op keeping the panel
        // up (`pin_chrome::MenuRow::disabled`). Otherwise detach in place - this window becomes a
        // standalone window of this process and the tray spawns a replacement hover viewer
        // (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`); panel closes.
        Some(PinMenuRow::Detach) if crate::app::detach::is_detached() => true,
        Some(PinMenuRow::Detach) => {
            super::pin_detach::detach_the_pinned_window();
            false
        }
        // Collapse to the taskbar stand-in anchored on the minimize button (`MinimizeTo(Taskbar)` ->
        // `collapse_pin_to` -> `collapse_pin_to_at(_, None)`), ignoring `pin_minimize_to`.
        Some(PinMenuRow::ToTaskbar) => {
            ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
            false
        }
        // `PinCommand::Close`: command loop ends the pin (`end_pin_state(Reason::Closed)`), the same
        // road as Esc, caption Close, sound-card Close, bubble Close and taskbar close.
        Some(PinMenuRow::Close) => {
            ask_pin(PinCommand::Close);
            false
        }
        // Playback/walk rows go through the command queue (`ask_pin`): the player and walk live on
        // the loop. `TogglePlayback`; `NextFile`/`PreviousFile` are the always-walk commands (same as
        // caption chevrons and bubble walk rows, `shared_menu_row_press`).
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
        // Hand-off rows (armed on press via `pin.menu.hand_off`, made on release in
        // `pin_menu_hand_off_release`): a window raised while the button is still down would get the
        // release as its own click. Panel closes like a choice's; `pinned_menu_press` keeps capture
        // and the named playlist row while `hand_off` is armed.
        //
        // File is `open_pinned_row()`: the playlist row named by the right-click when the band is open
        // (`pin_playlist::name_the_row_a_menu_is_over`), else the pinned file.
        Some(PinMenuRow::OpenInDefaultApp) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::DefaultApp));
            false
        }
        Some(PinMenuRow::OpenWithList) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::OpenWithList));
            false
        }
        // `OpenPath`: only file row that hands nothing to another program - pin stays up and keeps
        // playing while `reveal_in_explorer` opens the folder with the file selected on a worker
        // thread. Armed on press, made on release for the same raised-window reason as the two rows
        // above.
        Some(PinMenuRow::OpenPath) => {
            with_pin(|pin| pin.menu.hand_off = Some(PinMenuHandOff::OpenPath));
            false
        }
        // `Details`: `src/ui/details_card.rs::show(hwnd, &path)` on `open_pinned_row()`; no hand-off
        // armed. GOTCHA: runs a nested modal loop until the card is dismissed (disables owner); no
        // lock is held here across it. Panel closes after the call returns.
        Some(PinMenuRow::Details) => {
            if let Some(path) = open_pinned_row() {
                unsafe { crate::ui::details_card::show(hwnd, &path) };
            }
            false
        }
        // Rule row: no-op; panel stays up (`menu_row_at` still returns its index).
        Some(PinMenuRow::Separator) => true,
        None => match paint
            .flyout
            .as_ref()
            .and_then(|flyout| pin_chrome::menu_row_at(&flyout.popup, x, y))
        {
            // Flyout row: index is the choice index (no separators inside a flyout). Uses
            // `END_OF_FILE_CHOICES` when `end_of_file` is up, else `SEEK_CHOICES` for Hover Seek or
            // Pin Mode Seek; returns false so both panels close.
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
            // No row hit (main-panel pad or anywhere outside both panels): returns false, whole menu
            // closes.
            None => false,
        },
    }
}

/// Press on a non-card pinned window's menu (page-own rows + bubble rows); returns whether the
/// panel stays up.
///
/// Page-own rows are tried first (`CaptionText` -> `CAPTION_COPY_ROWS` via
/// `caption_copy_row_press`; `Text` -> `TEXT_MENU_ROWS` via `text_menu_row_press`; `InfoPanel`
/// own rows are handled earlier in `pinned_menu_press`), then
/// `bubble_menu_rows(kind, true, page.settings())` indexed after `page.own_rows()` and answered by
/// `shared_menu_row_press`.
///
/// The two rows the shared handler walks differently get injected roads: `ToBubble` ->
/// `ask_pin(PinCommand::MinimizeToAt(Bubble, (x, y)))` (bubble centred on the press point, not
/// the minimize button), `ToTaskbar` -> `ask_pin(PinCommand::MinimizeTo(Taskbar))` (forces the
/// taskbar stand-in; see `collapse_pin_to_at`).
///
/// No row opens a flyout (`pinned_menu_paint` builds none for a non-card pin), so a press on no
/// row (pad or outside the panel) closes the menu (`false`).
unsafe fn shared_menu_press(hwnd: HWND, paint: &PinMenuPaint, x: i32, y: i32) -> bool {
    let page = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.page))
        .unwrap_or_default();
    // Kind read once for `page.over(kind)` and `bubble_menu_rows(kind, ..)`: same media snapshot
    // for page-own and shared rows.
    let kind = current_media_type();
    let page = page.over(kind);

    // Page-own rows stand above the shared ones. `InfoPanel` own rows were answered in
    // `pinned_menu_press`; here `CaptionText`/`Text` own rows are tried first, then the shared
    // rows are indexed after subtracting `page.own_rows()` (`PinMenuPage::own_rows`).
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

    // Rebuild the shared rows exactly as `pinned_menu_paint` does (`bubble_menu_rows(kind, true,
    // page.settings())`, wrapped by `bubble_menu_chrome_rows` for paint) so the panel index maps
    // to the same `BubbleMenuRow` (`src/ui/preview_window/pin_bubble.rs::bubble_menu_rows`).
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
        // No row hit (pad or outside the panel): returns false, menu closes.
        None => false,
    }
}

/// Whether row `y` (window client px) lies in a model pin's band.
///
/// CONTRACT: media kind `Model` (`current_media_type_try`, non-blocking), pin standing, not
/// collapsed, `y >= pin.caption`. The band is f3d's pointer, not this window's: `window_proc`
/// sends right/middle presses there to `f3d_player::press_the_models_band_with` ->
/// `answer_a_models_band` (left presses reach it after the chrome arms in `pinned_press_on`).
/// The caption strip above (`y < pin.caption`) is the only chrome a model pin keeps; it asks
/// `Chrome` in `pin_right_click_page`. Collapsed pin: false (bubble rows, no picture).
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

/// Put the pin's own menu up at screen point `(x, y)` on `page` (right-click on the pin window,
/// or persistent Info Panel right-click: `src/ui/preview_window/pin_info_panel.rs::show_panel_menu`).
///
/// A second right-click on a row of the open panel passes `window_proc`'s
/// `pin_menu_point_is_outside` guard and runs normal right-click handling (`pin_right_click_answer`
/// -> typically `open_pin_menu` again at the new point); a right-click off the panel rows is
/// closed earlier by `window_proc` (`close_pin_menu`).
///
/// A right-click over the playlist band names the band row under it
/// (`pin_playlist::name_the_row_a_menu_is_over`): that row is the file the three file rows act on
/// while the menu is up and gets the band's semi-highlight; a right-click elsewhere clears the
/// named row.
/// Caller resolves the page and whether a menu opens at all (`pin_right_click_answer`,
/// `pin_right_click_page`: transport bar -> None; text page -> `Text`; caption -> `Chrome`,
/// upgraded to `CaptionText` on the caption's written line in `window_proc`).
///
/// Resets menu state: `open = true`, `page`, `point`, hover/timer fields to None, all three
/// flyout flags false, `hand_off` None. Takes pointer capture on `hwnd` (`SetCapture`) so presses
/// anywhere reach `pinned_menu_press`; then repaints the pin and the menu window.
///
/// UNIT: `(x, y)` screen px (stored in `pin.menu.point`; `pinned_menu_paint` anchors the panel
/// against `work_area_at(x, y)` and shifts panels to screen coords).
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
    // Name the band row under the press point (`Some((x, y))` screen px; `name_the_row_a_menu_is_over`
    // converts to the card's client coords) so the file rows act on that row and the band
    // semi-highlights it; the pointer is on the menu panel from here on, not on the band.
    pin_playlist::name_the_row_a_menu_is_over(hwnd, Some((x, y)));
    // Pointer capture on `hwnd` while the menu is up: presses anywhere (other apps, taskbar) arrive
    // at this window first; `window_proc` closes the menu on a press off the rows
    // (`pin_menu_point_is_outside`) instead of letting it reach what was aimed at. Without capture
    // only the Explorer hook poll sees it, a tick later (`take_pin_menu_dismiss`).
    let _ = SetCapture(hwnd);
    render_layered_preview(hwnd);
    render_pin_menu();
}

/// Page of the pin window's own menu a right-click at client row `y` asks for; `None` where no
/// menu opens. UNIT: `y` window client px; `x` is irrelevant because the strips span the window.
///
/// Order:
/// 1. `pin_shows_an_audio_card(pin)` -> `Chrome` on every row (sound card has no caption or bar;
///    its playlist band rows are menu rows too).
/// 2. `pinned_transport_bar_of(pin)` with `bar.wanted && y >= bar.top` -> `None` (a film's
///    transport bar is the player's own strip; see `pinned_transport_geometry`).
/// 3. `y < pin.caption` -> `Chrome` (caption strip; `window_proc` upgrades to `CaptionText` on
///    the caption's written line).
/// 4. `TEXT_PREVIEW_HOLDING` -> `Text` (any preview holding `text_state`: pinned text, archive or
///    Peazip listing; `TEXT_MENU_ROWS` = `Select All`, `Copy`, `Find`, `Find Next`, separator,
///    above the shared bubble rows; `PinMenuPage::over` keeps `Text` over Text|Archive|Peazip).
/// 5. else `Body`.
///
/// `Chrome`/`CaptionText`/`InfoPanel` keep the settings rows (`PinMenuPage::settings`); `Body`
/// and `Text` do not. `InfoPanel` is opened directly by
/// `src/ui/preview_window/pin_info_panel.rs::show_panel_menu`, never from here.
///
/// A pinned text page asks this window's `Text` page: text/archive/Peazip right-click menus are
/// pinned-only. Hover text previews are look-only and open no menu (`window_proc` lets their
/// right-click fall through to `DefWindowProcW`). A running engine
/// page stands in front of the pin and takes the band's presses itself
/// (`src/ui/preview_window/pin_lifecycle.rs::a_running_page_holds_the_band`); the caption above
/// it still reaches here. A film's host is click-through (`HTTRANSPARENT`), so its band above the
/// transport bar does reach here (`Body`).
pub(super) fn pin_right_click_page(y: i32) -> Option<PinMenuPage> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;

    if pin_shows_an_audio_card(pin) {
        return Some(PinMenuPage::Chrome);
    }

    // Film transport bar (bottom strip): refuse the press as the player's (`None`) when the bar is
    // shown (`bar.wanted`) and `y >= bar.top`. GOTCHA: use `pinned_transport_bar_of(pin)`, not
    // `pinned_transport_geometry()`: this guard already holds `PIN_STATE` (non-reentrant Mutex).
    if pinned_transport_bar_of(pin).is_some_and(|bar| bar.wanted && y >= bar.top) {
        return None;
    }

    // Caption strip (`y < pin.caption`): `Chrome`, the only page here with settings rows
    // (`PinMenuPage::settings`); media below is `Text` or `Body` (no settings rows).
    if y < pin.caption {
        return Some(PinMenuPage::Chrome);
    }

    // Text preview below the caption (`TEXT_PREVIEW_HOLDING`): `Text` page, its four own commands
    // (`Select All`, `Copy`, `Find`, `Find Next`) + separator above the shared window rows.
    if TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) {
        return Some(PinMenuPage::Text);
    }

    Some(PinMenuPage::Body)
}

/// What a right-click on a pinned window asks for: its menu on a page, or a loop command under
/// `QoL` right-click navigation (`Pin Mode -> QoL -> Plain Right Click Navigates`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum PinRightClickAnswer {
    /// The window's own menu on this page of it (see `PinMenuPage`).
    Menu(PinMenuPage),
    /// A `PinCommand` for the loop queue (`ask_pin`), same road as a caption button.
    Command(PinCommand),
}

/// `QoL` right-click navigation zone command for client `x` in a window `width` wide:
/// `x < width / 9` -> `PreviousFile`; `x > width - width / 9` -> `NextFile`; else `Maximize`
/// (toggles maximize/restore). `width < 9` or negative -> `side = 0`, always `Maximize`.
/// UNIT: physical px, integer division.
///
/// WHY `PreviousFile`/`NextFile` (always-walk) and not `Previous`/`Next`: the latter move a text
/// caret on a pinned page (`src/ui/preview_window/pin_geometry.rs::pin_command_request`), while a
/// press on a picture's band walks the
/// folder like a caption chevron; text pages never call this (`pin_right_click_answer` returns
/// `Menu` for `Text`).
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

/// What a right-click at client `(x, y)` of a pinned window `width` wide asks for, from `Ctrl`
/// state and `ctrl_right_click_menu` (`Pin Mode -> QoL -> Plain Right Click Navigates`).
///
/// CONTRACT:
/// - `!ctrl_right_click_menu || ctrl_down`: `Menu(pin_right_click_page(y)?)` (transport bar ->
///   `None`).
/// - Switch on, plain right-click: non-`Body` pages stay `Menu(page)` - a caption strip or sound
///   card (`Chrome`) and a pinned text/archive page (`Text`) never walk or maximize. `Body` asks
///   `Menu(page)` when handed whole to Chromium's viewer, else
///   `Command(pin_right_click_zone(x, width))`.
///
/// Handed whole to the viewer: `current_media_type_try() == Some(MediaType::Pdf)` &&
/// `the_pinned_document_is_full()` && `viewer_pdf_for(path).is_some()`
/// (`src/engines/pdf_viewer.rs::chromium_draws` plus the media kind). A full-mode document in
/// Chromium's viewer is worked in there, so a right-click anywhere in its band is the menu's;
/// Full Mode off (this app's raster page), a non-Pdf media, or an unresolved whole artifact
/// (`viewer_pdf_for` None, e.g. Office with no whole export landed) navigates as a picture.
///
/// A model's band never reaches here: `window_proc` sends right-clicks there to
/// `f3d_player::press_the_models_band_with` first (`pin_band_is_the_models`).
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

    // Non-Body pages (`Chrome`: caption strip or whole sound card; `Text`: pinned text/archive
    // page) answer with the menu in every zone; only Body navigates (`pin_right_click_page` never
    // returns CaptionText/InfoPanel here).
    if page != PinMenuPage::Body {
        return Some(PinRightClickAnswer::Menu(page));
    }

    // Body handed whole to Chromium's PDF viewer (media `Pdf` + full mode + `viewer_pdf_for`
    // resolves) stays the menu's in every zone; the document is worked in the viewer window.
    // Full Mode off (one-page raster), non-Pdf media, or a whole artifact not resolved
    // (`viewer_pdf_for` None) is not handed to the viewer and navigates.
    let handed_to_the_viewer = current_media_type_try() == Some(MediaType::Pdf)
        && the_pinned_document_is_full()
        && pinned_path()
            .is_some_and(|path| crate::engines::pdf_viewer::viewer_pdf_for(&path).is_some());
    if handed_to_the_viewer {
        return Some(PinRightClickAnswer::Menu(page));
    }

    Some(PinRightClickAnswer::Command(pin_right_click_zone(x, width)))
}

/// Whether `pin.menu.open` is set (false when no pin). Unlike `pin_menu_open` this ignores
/// `pin.collapsed`; `window_proc` guards captured press/middle/right handling with it.
pub(super) fn pin_menu_is_open() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.menu.open))
        .unwrap_or(false)
}

/// Whether screen point `(x, y)` is on no row of either open menu panel (`paint.popup` or its
/// flyout): panel pads and everywhere outside both panels count as outside. `false` when no menu
/// is up (`pinned_menu_geometry()` None).
///
/// CONTRACT: checked with `pin_chrome::menu_row_at` on both panels (not panel rects). `window_proc`
/// calls this on a captured left/right press while `pin_menu_is_open()`: `true` closes the menu
/// and swallows the press instead of answering it on the card; a point on the card beside the menu
/// is outside, the same as a point on another app.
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

/// Close the card's menu if open; returns whether one was open.
///
/// Clears `pin.menu.open`, the named band row and pointer capture, repaints the pin, and lets
/// `render_pin_menu` hide the menu window; the pin stays standing. Callers: `window_proc`
/// (`WA_INACTIVE`, any non-modifier key incl. Esc, captured press off the rows, middle press),
/// `pin_drag` capture-loss, tests. The Explorer hook's outside-press ask has its own tick road
/// (`take_pin_menu_dismiss`).
pub(super) unsafe fn close_pin_menu(hwnd: HWND) -> bool {
    let mut was_up = false;
    with_pin(|pin| {
        if pin.menu.open {
            was_up = true;
            pin.menu.open = false;
        }
    });
    if was_up {
        // Named band row is the menu's semi-highlight: clear it with the menu so no row stays
        // marked for a panel that is gone (`pin_playlist::forget_the_row_a_menu_named`).
        pin_playlist::forget_the_row_a_menu_named();
        release_pin_capture(hwnd);
        render_layered_preview(hwnd);
        render_pin_menu();
    }
    was_up
}

/// Take the Explorer hook's dismiss ask and close the card and/or bubble menu; returns whether
/// either was up.
///
/// The ask is `PIN_MENU_DISMISS_REQUESTED` (raised by `request_pin_menu_dismiss`,
/// `src/ui/preview_window/requests.rs`, from the Explorer hook); `swap(false)` takes it once and
/// returns `false` immediately when not set. Only the menu goes, the pin stands.
///
/// ORDER: clear the card menu flag and named row, then `close_pin_bubble_menu` (bubble is the
/// pin's own window while collapsed, so the hook's outside press is outside the bubble too;
/// `src/shell/explorer_hook/window_state.rs::bubble_window_is_at`), then `render_pin_menu` hides
/// the card menu window when geometry is gone. Return true -> caller `event_loop` tick releases
/// capture and repaints the pin (`src/ui/preview_window/event_loop.rs`). Trace: `note_a_pin_click`
/// sends the taken ask and whether either menu was up (`DISMISS taken ...`).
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
        // Named band row is the menu's mark: clear it with the card menu, same as `close_pin_menu`.
        // Caller repaints the pin: the ask returns `was_up || bubble_was_up` and the tick repaints
        // (`pin_playlist::forget_the_row_a_menu_named`).
        pin_playlist::forget_the_row_a_menu_named();
    }
    let bubble_was_up = unsafe { close_pin_bubble_menu() };
    unsafe { render_pin_menu() };

    // Trace line for the preview side (`note_a_pin_click`, sent only when `RHP_HOOK_TRACE` or
    // `RHP_PIN_TRACE` is set): flag value before swap, and whether either menu was up. Hook side
    // writes `DISMISS press ... published ...` on its pinned tick
    // (`src/shell/explorer_hook/main_loop.rs`; see `note_pin_click!`).
    crate::app::seam::note_a_pin_click(format!(
        "DISMISS taken  asked {}  menu_up {}",
        asked as u8,
        (was_up || bubble_was_up) as u8,
    ));

    was_up || bubble_was_up
}
