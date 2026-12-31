//! The pin's bubble: the round window a collapsed pin leaves on the desktop, its painted art,
//! its menu, and the drag that carries it.
//!
//! `bubble_art` picks what is painted: `Video` -> newest `bubble_stream` frame else
//! `BUBBLE_FRAME`; `NativeVideo` -> `bubble_thumbnail` of the engine frame; `Pdf` -> page one in
//! `BUBBLE_FRAME`; other `has_bubble_picture()` kinds -> `bubble_thumbnail`; `Audio` while playing
//! -> `audio_meter::output_bands()` or `Level` fallback; else none. Over it goes the kind's
//! `pin_chrome::BubbleMark` (`media_types.rs::MediaType::bubble_mark`: Play/Pause for
//! Video/NativeVideo/Audio, Page for Text/Archive/Peazip, Picture otherwise; Play/Pause also over
//! art). An external-player `Video` holds no in-process frame: its still is grabbed on a thread
//! (`grab_bubble_frame` -> `screenshot_of_the_film` for mpv else `grab_video_frame`) and its moving
//! frames are decoded beside the player (`bubble_stream`).

use super::*;
// `SW_MINIMIZE`: `ask_the_pin_down` minimizes the window wearing the pin's taskbar button
// (`put_the_pins_window_in_the_taskbar`) instead of hiding it. `WS_MINIMIZEBOX`: on the bubble
// window (`pin_bubble_window`) so the Shell's Show Desktop can minimize it (`bubble_is_minimized`
// -> `pin_taskbar::a_button_is_owed`, making the stand-in supply the taskbar button).
use windows::Win32::UI::WindowsAndMessaging::{SW_MINIMIZE, WS_MINIMIZEBOX};

/// Window class name for the bubble: registered once in `event_loop.rs` (`bubble_class`, wndproc
/// `pin_bubble_proc`, no `CS_DBLCLKS`) and passed to `CreateWindowExW` in `pin_bubble_window`.
/// GOTCHA: the class carries no `CS_DBLCLKS`, so Windows never posts `WM_LBUTTONDBLCLK`: a double
/// press arrives as two `WM_LBUTTONDOWN`/`WM_LBUTTONUP` pairs and restores through
/// `bubble_click_restores` on the second release (`pin_bubble_proc` has no `WM_LBUTTONDBLCLK` arm).
pub(super) const PIN_BUBBLE_CLASS: PCWSTR = w!("RustHoverPreviewPinBubble");

/// The bubble window handle (`crate::app::seam::PIN_BUBBLE_HWND`), `0` before the run's first
/// bubble is created and after `destroy_pin_bubble`/`retire_the_bubble_window`.
///
/// Nonzero does not mean visible: a restored pin keeps the hidden HWND for reuse
/// (`hide_pin_bubble`), so visibility questions ask `showing_bubble_window`. The Explorer hook
/// reads it via `crate::app::seam::the_bubble_window` and
/// `src/shell/explorer_hook/window_state.rs::bubble_window_is_at`: the collapsed pin's own window
/// is hidden, so a press on the bubble belongs to the pin, not to the file under it.
pub(crate) use crate::app::seam::PIN_BUBBLE_HWND;

/// One square bubble frame: `pixels` is straight-alpha BGRA, `side * side * 4` bytes,
/// cover-scaled and centre-cropped; `side` is the square edge in physical px.
///
/// INVARIANT: every producer crops to the same square (`bubble_thumbnail`,
/// `screenshot_of_the_film`, `grab_a_frame`, `bubble_stream`); one value keeps picture and square
/// from being read apart.
#[derive(Clone)]
pub(super) struct BubbleFrame {
    pub(super) pixels: Vec<u8>,
    pub(super) side: u32,
}

/// The bubble's still/fallback frame: grabbed at collapse by `grab_bubble_frame` (external-player
/// `Video` screenshot/FFmpeg frame; `Pdf` page one), or replaced by the paused stream frame
/// `bubble_stream::settle` hands over (`keep_bubble_frame`). Read by `bubble_art` for `Video`
/// (fallback, and ring colour while streaming) and for `Pdf` (always).
///
/// Slot for the collapsed bubble, not pin state: cleared before each grab
/// (`grab_bubble_frame`), by `destroy_pin_bubble`, and on every non-collapsed tick of
/// `event_loop.rs::run_preview_window`.
pub(super) static BUBBLE_FRAME: Lazy<Mutex<Option<BubbleFrame>>> = Lazy::new(|| Mutex::new(None));

/// Repaint latch for the collapsed bubble: set when the `grab_bubble_frame` thread finishes
/// (frame or not), on every decoded stream frame (`bubble_stream::read_frames`), when
/// `bubble_stream::settle` ends or refuses a stream (`bubble_stream::end`/`refuse`), or when
/// `MediaData::take_native_video_frame` delivers a new engine frame
/// (`event_loop.rs::run_preview_window`).
///
/// The preview loop `swap(false)`s it in the collapsed branch and repaints on `true`
/// (`repaint_pin_bubble`), so each raise costs one repaint; raising it for a grab that answered
/// nothing is one repaint of the unchanged bubble, not a flag left standing (which would repaint
/// every tick). Live frames need the latch because at volume 0 a film has no moving clock bars
/// (`bubble_bars_are_moving` is false: mpv gets `--aid=no` via
/// `video_launch::launched_without_audio`, ffplay/media engine run at volume 0).
pub(super) static BUBBLE_FRAME_READY: AtomicBool = AtomicBool::new(false);

/// Wave speed for the `BubbleArtOwned::Level` fallback bars.
/// UNIT: radians/sec; `render_pin_bubble` computes `phase = UNIX_EPOCH secs * this` and passes it
/// to `pin_chrome::peak_bars(level, phase)`; `Bands`/`Picture` ignore `phase`.
/// WHY wall-clock rather than a repaint counter: bar travel tracks elapsed time regardless of the
/// loop cadence (`BUBBLE_REPAINT` in `event_loop.rs::run_preview_window`).
const BUBBLE_PHASE_RADIANS_PER_SECOND: f32 = 2.4;

/// A live bubble drag: `((offset_x, offset_y), (press_x, press_y))` in physical px, measured at
/// `WM_LBUTTONDOWN` in `pin_bubble_proc` — pointer offset from the window's top-left
/// (`window_origin`) and pointer screen position.
/// UNIT: offset places the window in `drag_pin_bubble` (`cursor - offset`, so the bubble is
/// carried at the grabbed point, not centred); press point is the click/slop baseline.
pub(super) type BubbleDrag = ((i32, i32), (i32, i32));

/// Active drag slot (`Some` between `WM_LBUTTONDOWN` and release/capture loss/menu-open release);
/// read by `bubble_is_being_dragged`/`carry_bubble_drag`, cleared by `drop_bubble_drag`,
/// `destroy_pin_bubble` and `pin_lifecycle.rs::end_pin_beside_the_state`.
pub(super) static PIN_BUBBLE_DRAG: Lazy<Mutex<Option<BubbleDrag>>> = Lazy::new(|| Mutex::new(None));

/// Message-wait timeout inside `carry_bubble_drag` (`MsgWaitForMultipleObjectsEx`, ms).
///
/// The wait returns on queued input (normally pointer move/release) or this timeout; the timeout
/// re-checks exit conditions (`GetCapture() != hwnd`, `!bubble_is_being_dragged()`, `!RUNNING`,
/// `Carry::is_exhausted`) when no message arrives, e.g. capture lost without
/// `WM_CAPTURECHANGED`.
pub(super) const PIN_BUBBLE_DRAG_WAIT_MS: u32 = 100;

/// Outer bound on `carry_bubble_drag` (ms), same value and role as
/// `src/ui/preview_window/tick.rs::PIN_DRAG_WAIT_MS` used by `carry_pin_drag_with_the_hand`:
/// `Carry::begin` sets the deadline and the loop exits once `Carry::is_exhausted()`.
///
/// WHY: a held button can otherwise keep the pump loop forever; past the bound `carry_bubble_drag`
/// returns to the message loop with `PIN_BUBBLE_DRAG` still set, so further moves still apply
/// through `WM_MOUSEMOVE` (`drag_pin_bubble`) and release or capture loss ends the drag.
pub(super) const PIN_BUBBLE_DRAG_CARRY_MS: u64 = 2_000;

/// Whether the current press passed the drag slop: set by `drag_pin_bubble` past
/// `logical_px(96, PIN_DRAG_SLOP_PIXELS).max(2)` Manhattan px; cleared at each `WM_LBUTTONDOWN`,
/// by `destroy_pin_bubble`, and at pin end (`pin_lifecycle.rs::end_pin_beside_the_state`). Read at
/// `WM_LBUTTONUP` by `bubble_click_restores`.
pub(super) static PIN_BUBBLE_MOVED: AtomicBool = AtomicBool::new(false);

/// Whether the hand has dragged this bubble since `show_pin_bubble` cleared it: set past the slop
/// by `drag_pin_bubble`; read by `restore_pin` — false restores the pin at its own box, true
/// re-places the window beside the bubble (`placed_pin_box`), and every restore clears it.
pub(super) static PIN_BUBBLE_CARRIED: AtomicBool = AtomicBool::new(false);

/// Whether the left press in progress landed on a bubble that already held focus: stored at
/// `WM_LBUTTONDOWN`, consumed at `WM_LBUTTONUP` by `bubble_click_restores` (first click focuses,
/// second unmoved click restores), cleared by `open_bubble_menu`.
pub(super) static BUBBLE_PRESS_FOCUSED: AtomicBool = AtomicBool::new(false);

/// Whether the bubble window holds keyboard focus (`GetFocus()` matches `PIN_BUBBLE_HWND`, read on
/// the preview loop thread). Read by `pin_bubble_proc` for first-click vs restore-click, and by
/// `event_loop.rs::run_preview_window` as the `bubble_focused` gate of
/// `pin_walk.rs::pin_key_restores_bubble` (a focused bubble answers Space itself through
/// `bubble_space_command`; the collapsed pin-key path must not double-answer).
pub(super) fn bubble_is_focused() -> bool {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return false;
    }
    unsafe { GetFocus() == HWND(hwnd as *mut _) }
}

/// Whether Space in a focused bubble means play/pause for `kind`: `Video`, `NativeVideo`, `Audio`.
pub(super) fn bubble_space_toggles(kind: Option<MediaType>) -> bool {
    matches!(
        kind,
        Some(MediaType::Video) | Some(MediaType::NativeVideo) | Some(MediaType::Audio)
    )
}

/// Command a non-repeat Space keydown in a focused bubble asks for (`pin_bubble_proc`
/// `WM_KEYDOWN`).
///
/// CONTRACT: `PinCommand::TogglePlayback` for `Video`/`NativeVideo`/`Audio` unless
/// `prioritize_shortcuts` (`Prioritize Shortcuts` config) is on; otherwise `PinCommand::PinKey`,
/// whose `pin_geometry.rs::pin_command_request` arm restores a collapsed pin — the same conflict
/// rule as a focused standing pin's `PinKey` arm.
pub(super) fn bubble_space_command(
    kind: Option<MediaType>,
    prioritize_shortcuts: bool,
) -> PinCommand {
    if bubble_space_toggles(kind) && !prioritize_shortcuts {
        PinCommand::TogglePlayback
    } else {
        PinCommand::PinKey
    }
}

/// Whether releasing the left button restores the pin: true only for an unmoved click on a
/// bubble that already held focus (`was_focused && !moved`). The first, focusing click stays a
/// bubble so its own Space (`bubble_space_command`) has a window to land on.
pub(super) fn bubble_click_restores(was_focused: bool, moved: bool) -> bool {
    was_focused && !moved
}

/// One row of the bubble/pinned-window menu. Order and inclusion: `bubble_menu_rows`; shared
/// press handling: `shared_menu_row_press` (`pin_menu.rs::shared_menu_press` and
/// `bubble_menu_press`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum BubbleMenuRow {
    /// Toggle this pin's document mode: `Preview Settings → Document → Pin Mode → Full Mode` turned
    /// over for this pin only, setting untouched (`switch_document_mode` ends the pin and re-takes
    /// it through a hover of its file in the other mode).
    ///
    /// First row, over a `Separator`, only when `standing` and `a_document_kind(kind)`
    /// (`bubble_menu_rows`); a bubble's menu (`standing == false`) never carries it. Label names
    /// the mode a press switches to (`bubble_menu_row_label`).
    FullMode,
    /// Maximize the pin's window, or restore it when maximized: `PinCommand::Maximize`, the same
    /// command the caption's Maximize button asks (`pin_input.rs`), handled by
    /// `pin_geometry.rs::toggle_pin_maximized`. Standing menus only (`bubble_menu_rows`).
    Maximize,
    /// Play/pause the pinned media (`PinCommand::TogglePlayback` ->
    /// `pin_playback.rs::toggle_pinned_by_key`).
    Toggle,
    /// Next file in the folder (`PinCommand::NextFile`), like the pin's arrow.
    NextFile,
    /// Previous file in the folder (`PinCommand::PreviousFile`).
    PreviousFile,
    /// Divider rule (`MenuMark::Separator`); a press on it is a no-op and the panel stays up.
    /// Placed under `FullMode`, under the walk, under the standing window group, under
    /// `PauseOnMinimize`, and under the minimize-place picks.
    Separator,
    /// Toggle `Pause on Minimize` for the pinned kind: `config.pin_pause_video` (Video/NativeVideo)
    /// or `config.pin_pause_audio` (Audio), read via
    /// `pin_lifecycle.rs::pin_pause_video`/`pin_pause_audio`; the tray switch is
    /// `Preview Settings → Video|Audio → Pin Mode → Pause on Minimize`.
    PauseOnMinimize,
    /// Pick the next minimize's place: the desktop bubble (`config.pin_minimize_to =
    /// PinMinimizeTo::Bubble` via `set_pin_minimize_to`).
    MinimizeToBubble,
    /// Pick the other place: the app's taskbar stand-in (`PinMinimizeTo::Taskbar`).
    MinimizeToTaskbar,
    /// Collapse this standing pin now into a bubble centred where the row was pressed
    /// (`pin_menu.rs::shared_menu_press` -> `PinCommand::MinimizeToAt(Bubble, point)`); standing
    /// menus only (`bubble_menu_rows`), as a bubble is already collapsed.
    ToBubble,
    /// Detach this pin into a standalone window: this viewer leaves the hover/preview ring and the
    /// tray spawns a replacement hover viewer, so the window is no longer a tray pin, preview
    /// target or listing follower (`pin_detach::detach_the_pinned_window`, `crate::app::detach`).
    ///
    /// Stands above `ToBubble`/`ToTaskbar` because it exits the pin model rather than moving the
    /// pin; listed disabled when already detached (`bubble_menu_chrome_rows`,
    /// `pin_chrome::MenuRow::disabled`).
    Detach,
    /// Collapse this pin now into the taskbar: standing pin -> `PinCommand::MinimizeTo(Taskbar)`
    /// (`pin_menu.rs::shared_menu_press`); collapsed bubble -> `bubble_to_taskbar`
    /// (`bubble_menu_press`). On a bubble the `MinimizeTo*` rows above only change the setting.
    ToTaskbar,
    /// End the pin (`PinCommand::Close`).
    Close,
}

/// Ordered menu rows for a bubble (`standing == false`, `settings == true`) or a pinned window's
/// own menu (`standing == true`, `settings` from `pin_menu::PinMenuPage::settings`).
///
/// Order: `FullMode` + rule (standing document kinds), then `Toggle` for a playing bubble
/// (`!standing && bubble_space_toggles(kind)`), the walk (`NextFile`, `PreviousFile`), a rule;
/// standing: `Maximize`, optional `Toggle`, rule; if `settings`: optional `PauseOnMinimize`
/// (`bubble_pause_on_minimize(kind).is_some()`) + rule, `MinimizeToBubble`, `MinimizeToTaskbar`,
/// rule; then `Detach`, `ToBubble` (standing only), `ToTaskbar`, `Close`.
///
/// `standing`: a pinned window has a caption to maximize and a bubble to collapse into; a bubble
/// has neither, so it opens on `Toggle` when the kind plays and on the walk otherwise
/// (`BubbleMenuRow::Maximize`, `BubbleMenuRow::ToBubble`).
///
/// `settings`: adds the up-to-three setting rows (`PauseOnMinimize`, the two `MinimizeTo*` picks).
/// `PinMenuPage::settings` is true for `Chrome`, `CaptionText`, `InfoPanel`, false for `Body`,
/// `Text`; a bubble passes `true`. `FullMode` ignores `settings` (not a setting row) and appears
/// on every page of a standing document pin (`BubbleMenuRow::FullMode`).
pub(super) fn bubble_menu_rows(
    kind: Option<MediaType>,
    standing: bool,
    settings: bool,
) -> Vec<BubbleMenuRow> {
    let mut rows = Vec::with_capacity(14);
    // `FullMode` leads a standing document pin's menu on every page (including `Body`, where
    // `settings` is false): conversion is about the document, not a setting row. Bubbles never
    // get it. A detached window keeps it live (`switch_document_mode`; `bubble_menu_chrome_rows`
    // only disables `Detach`).
    if standing && a_document_kind(kind) {
        rows.push(BubbleMenuRow::FullMode);
        rows.push(BubbleMenuRow::Separator);
    }
    // Walk rows: below `FullMode` when present, else at the top. A playing bubble puts `Toggle`
    // above the walk because it has no standing `Maximize` group below.
    if !standing && bubble_space_toggles(kind) {
        rows.push(BubbleMenuRow::Toggle);
    }
    rows.push(BubbleMenuRow::NextFile);
    rows.push(BubbleMenuRow::PreviousFile);
    rows.push(BubbleMenuRow::Separator);
    // Standing window group: `Maximize`, plus `Toggle` when the kind plays, then a rule.
    if standing {
        rows.push(BubbleMenuRow::Maximize);
        if bubble_space_toggles(kind) {
            rows.push(BubbleMenuRow::Toggle);
        }
        rows.push(BubbleMenuRow::Separator);
    }
    if settings {
        if bubble_pause_on_minimize(kind).is_some() {
            rows.push(BubbleMenuRow::PauseOnMinimize);
            rows.push(BubbleMenuRow::Separator);
        }
        rows.push(BubbleMenuRow::MinimizeToBubble);
        rows.push(BubbleMenuRow::MinimizeToTaskbar);
        rows.push(BubbleMenuRow::Separator);
    }
    // `Detach` precedes `ToBubble`/`ToTaskbar`: it exits the pin model instead of moving the pin,
    // and a collapsed pin is still a pin that can be detached.
    rows.push(BubbleMenuRow::Detach);
    // `ToBubble` for a standing pin only (a bubble has nowhere further to collapse); `ToTaskbar`
    // and `Close` close every menu.
    if standing {
        rows.push(BubbleMenuRow::ToBubble);
    }
    rows.push(BubbleMenuRow::ToTaskbar);
    rows.push(BubbleMenuRow::Close);
    rows
}

/// Whether `kind` is a document kind that can be held whole in Chromium's viewer (`Pdf`, `Office`,
/// `Libre`, `Calibre`), and so carries `BubbleMenuRow::FullMode` on a standing pin's menu. Asked
/// of the kind alone, not of whether a viewer is up, so the row exists with Full Mode off (off is
/// the state the row switches out of).
fn a_document_kind(kind: Option<MediaType>) -> bool {
    matches!(
        kind,
        Some(MediaType::Pdf | MediaType::Office | MediaType::Libre | MediaType::Calibre)
    )
}

/// Whether the pin on screen offers the caption's Full Mode button (`a_document_kind` of
/// `current_media_type()`): a document pin in either mode (Full Mode media is the viewer's `Pdf`
/// kind; outside it the source kind; both are document kinds).
///
/// Asked of the media type rather than the menu so caption paint (`paint.rs`), hit-testing
/// (`pin_input.rs::pinned_caption_geometry`/`caption_button_at`), tooltip layout
/// (`pin_chrome_layout.rs`) and the seam box strip (`preview_window.rs::publish_pin_button_boxes`)
/// agree.
pub(super) fn full_mode_button_offered() -> bool {
    a_document_kind(current_media_type())
}

/// `Pause on Minimize` value for `kind`: `Some(pin_pause_video())` for `Video`/`NativeVideo`,
/// `Some(pin_pause_audio())` for `Audio`, `None` for kinds whose menu carries no switch row.
fn bubble_pause_on_minimize(kind: Option<MediaType>) -> Option<bool> {
    match kind {
        Some(MediaType::Video) | Some(MediaType::NativeVideo) => Some(pin_pause_video()),
        Some(MediaType::Audio) => Some(pin_pause_audio()),
        _ => None,
    }
}

/// Flip `config.pin_pause_video` (`Video`/`NativeVideo`) or `config.pin_pause_audio` (`Audio`)
/// under `CONFIG` lock and `save()`; other kinds are a no-op. Callers arrange repaint
/// (`bubble_menu_press` rebuilds `BUBBLE_MENU.rows` and calls `render_pin_bubble`).
fn toggle_pause_on_minimize(kind: Option<MediaType>) {
    if let Ok(mut config) = CONFIG.lock() {
        match kind {
            Some(MediaType::Video) | Some(MediaType::NativeVideo) => {
                config.pin_pause_video = !config.pin_pause_video
            }
            Some(MediaType::Audio) => config.pin_pause_audio = !config.pin_pause_audio,
            _ => return,
        }
        config.save();
    }
}

/// Write `config.pin_minimize_to = target` under `CONFIG` lock and `save()`; only changes where
/// the next minimize goes (`pin_minimize_to`), nothing moves now. The next menu paint reads it for
/// the `Bullet` mark (`bubble_menu_row_mark` via `bubble_menu_chrome_rows`); the two picks are
/// one radio group (`PinMinimizeTo`).
fn set_pin_minimize_to(target: PinMinimizeTo) {
    if let Ok(mut config) = CONFIG.lock() {
        config.pin_minimize_to = target;
        config.save();
    }
}

/// Switch this pin's document mode from its menu row: ask a repin on the pinned file in the other
/// mode (`crate::app::seam::ask_for_a_repin(path, !the_pinned_document_is_full())`). No-op
/// without a pinned path.
///
/// WHY not the setting: `Preview Settings → Document → Pin Mode → Full Mode`
/// (`config.pdf_full_mode` via `pin_lifecycle.rs::a_new_pins_document_is_full`) only picks what
/// new pins start in; changing it here would affect later pins and race the repin's own end/reload
/// with a config reload and viewer close. The pin's mode is `the_pinned_document_is_full()`; the
/// ask carries the other.
///
/// WHY not convert in place: in Full Mode the pin's media is a 1x1 placeholder
/// (`media_data::a_documents_media`), so a live switch leaves an empty band, or asks Chromium for
/// a viewer over chrome laid out for an in-app page. Instead `event_loop.rs::run_preview_window`
/// ends the pin (`end_pin_state(Reason::Asked)`), raises a synthetic hover of the file, waits for
/// `pin_lifecycle.rs::pin_what_is_on_screen`, notes the mode (`note_the_next_pins_document_mode`)
/// and promotes the hover back to a pin in it.
///
/// Leaving Full Mode (`!full`) also destroys the real pin window
/// (`pin_real_window::destroy_real_pin_window`) so the promoted pin gets a fresh window without
/// the full pin's strips/surface/still. A detached window runs this road in its own process (the
/// ask slot is process-local) and `detach_open::settle` keeps it alive until promotion.
pub(super) fn switch_document_mode() {
    let Some(path) = pinned_path() else {
        return;
    };
    crate::app::seam::ask_for_a_repin(path, !the_pinned_document_is_full());
}

/// Answer a press on a `BubbleMenuRow` shared by both menus (bubble: `bubble_menu_press`;
/// pinned window: `pin_menu.rs::shared_menu_press`). Returns whether the panel stays up.
///
/// `to_bubble`/`to_taskbar` are injected roads for the rows the menus handle differently:
/// `pin_menu` passes `PinCommand::MinimizeToAt(Bubble, point)` / `MinimizeTo(Taskbar)`;
/// `bubble_menu_press` passes a `MinimizeTo(Bubble)` (unused: `ToBubble` is standing-only) and
/// `bubble_to_taskbar`. `PauseOnMinimize`, `Separator` and the already-detached `Detach` arm
/// return `true` (panel stays); every active pick returns `false` (panel closes).
pub(super) fn shared_menu_row_press(
    row: BubbleMenuRow,
    to_bubble: impl FnOnce(),
    to_taskbar: impl FnOnce(),
) -> bool {
    match row {
        // Asks `PinCommand::Maximize`, the caption Maximize button's own command (`pin_input.rs`);
        // `pin_geometry.rs::toggle_pin_maximized` handles it.
        BubbleMenuRow::Maximize => {
            ask_pin(PinCommand::Maximize);
            false
        }
        BubbleMenuRow::Toggle => {
            ask_pin(PinCommand::TogglePlayback);
            false
        }
        BubbleMenuRow::NextFile => {
            ask_pin(PinCommand::NextFile);
            false
        }
        // Mode switch via repin (`switch_document_mode`); panel closes so the pin is seen come
        // down and back up in the new mode. A detached window stays alive across the repin
        // (`detach_open::settle`).
        BubbleMenuRow::FullMode => {
            switch_document_mode();
            false
        }
        BubbleMenuRow::PreviousFile => {
            ask_pin(PinCommand::PreviousFile);
            false
        }
        BubbleMenuRow::Close => {
            ask_pin(PinCommand::Close);
            false
        }
        BubbleMenuRow::PauseOnMinimize => {
            toggle_pause_on_minimize(current_media_type());
            true
        }
        BubbleMenuRow::MinimizeToBubble => {
            set_pin_minimize_to(PinMinimizeTo::Bubble);
            false
        }
        BubbleMenuRow::MinimizeToTaskbar => {
            set_pin_minimize_to(PinMinimizeTo::Taskbar);
            false
        }
        BubbleMenuRow::ToBubble => {
            to_bubble();
            false
        }
        BubbleMenuRow::ToTaskbar => {
            to_taskbar();
            false
        }
        // Detach into a standalone window (`pin_detach::detach_the_pinned_window`); panel closes.
        // Already detached: row is drawn disabled (`bubble_menu_chrome_rows`) and this arm is a
        // no-op that keeps the panel up (`pin_chrome::MenuRow::disabled`).
        BubbleMenuRow::Detach if crate::app::detach::is_detached() => true,
        BubbleMenuRow::Detach => {
            super::pin_detach::detach_the_pinned_window();
            false
        }
        BubbleMenuRow::Separator => true,
    }
}

/// Text for a row (`crate::lang::tr!`): `Maximize` -> `pin.bubble.restore` when `maximized` else
/// `pin.bubble.maximize`; `Toggle` -> `pin.menu.pause` when `playing` else `pin.menu.play`;
/// `FullMode` -> `tray.preview_mode` when the pin is in Full Mode else `tray.pdf_full_mode`
/// (names the mode a press switches to; same keys as the caption tooltip in
/// `pin_model.rs::text_for`); walks -> `pin.menu.next_file`/`previous_file`; `PauseOnMinimize` ->
/// `tray.pause_on_minimize` (tray's word); picks/ways out -> `pin.bubble.minimize_to_bubble`,
/// `pin.bubble.minimize_to_taskbar`, `pin.menu.to_bubble`/`detach`/`to_taskbar`/`close`;
/// `Separator` -> empty string.
pub(super) fn bubble_menu_row_label(row: BubbleMenuRow, playing: bool, maximized: bool) -> String {
    match row {
        BubbleMenuRow::Maximize if maximized => crate::lang::tr!("pin.bubble.restore"),
        BubbleMenuRow::Maximize => crate::lang::tr!("pin.bubble.maximize"),
        BubbleMenuRow::Toggle if playing => crate::lang::tr!("pin.menu.pause"),
        BubbleMenuRow::Toggle => crate::lang::tr!("pin.menu.play"),
        // Label names the mode a press switches to: `Preview Mode` while Full Mode holds the
        // document in Chromium's viewer, `Full Mode` while the pin shows the single page this app
        // draws (`tray.preview_mode` / `tray.pdf_full_mode`).
        BubbleMenuRow::FullMode if the_pinned_document_is_full() => {
            crate::lang::tr!("tray.preview_mode")
        }
        BubbleMenuRow::FullMode => crate::lang::tr!("tray.pdf_full_mode"),
        BubbleMenuRow::NextFile => crate::lang::tr!("pin.menu.next_file"),
        BubbleMenuRow::PreviousFile => crate::lang::tr!("pin.menu.previous_file"),
        BubbleMenuRow::Separator => String::new(),
        BubbleMenuRow::PauseOnMinimize => crate::lang::tr!("tray.pause_on_minimize"),
        BubbleMenuRow::MinimizeToBubble => crate::lang::tr!("pin.bubble.minimize_to_bubble"),
        BubbleMenuRow::MinimizeToTaskbar => crate::lang::tr!("pin.bubble.minimize_to_taskbar"),
        BubbleMenuRow::ToBubble => crate::lang::tr!("pin.menu.to_bubble"),
        BubbleMenuRow::Detach => crate::lang::tr!("pin.menu.detach"),
        BubbleMenuRow::ToTaskbar => crate::lang::tr!("pin.menu.to_taskbar"),
        BubbleMenuRow::Close => crate::lang::tr!("pin.menu.close"),
    }
}

/// Mark for a row: `Separator` -> `MenuMark::Separator`; `PauseOnMinimize` ->
/// `MenuMark::Check(pause_on_minimize.unwrap_or(false))`; `MinimizeToBubble`/`MinimizeToTaskbar`
/// -> `MenuMark::Bullet` when it equals `minimize_to`; all else `MenuMark::None`.
fn bubble_menu_row_mark(
    row: BubbleMenuRow,
    pause_on_minimize: Option<bool>,
    minimize_to: PinMinimizeTo,
) -> pin_chrome::MenuMark {
    match row {
        BubbleMenuRow::Separator => pin_chrome::MenuMark::Separator,
        BubbleMenuRow::PauseOnMinimize => {
            pin_chrome::MenuMark::Check(pause_on_minimize.unwrap_or(false))
        }
        BubbleMenuRow::MinimizeToBubble if minimize_to == PinMinimizeTo::Bubble => {
            pin_chrome::MenuMark::Bullet
        }
        BubbleMenuRow::MinimizeToTaskbar if minimize_to == PinMinimizeTo::Taskbar => {
            pin_chrome::MenuMark::Bullet
        }
        _ => pin_chrome::MenuMark::None,
    }
}

/// Build painted `MenuRow`s from `bubble_menu_rows(kind, standing, settings)`: labels via
/// `bubble_menu_row_label`, marks via `bubble_menu_row_mark` (reads `pin_minimize_to()`), and
/// `disabled` only on `Detach` when `detached`. Shared by bubble menus (`open_bubble_menu`), the
/// non-card pinned window menu (`pin_menu.rs::pinned_menu_paint`), and detach tests.
///
/// `maximized` selects the maximize row's Restore/Maximize label. `detached`
/// (`crate::app::detach::is_detached`) keeps `Detach` listed but faded (`pin_chrome::MenuRow`; a
/// press is a no-op via `shared_menu_row_press`); a standing document pin's `FullMode` row stays
/// live in a detached window because that process handles its own repin (`switch_document_mode`).
pub(super) fn bubble_menu_chrome_rows(
    kind: Option<MediaType>,
    playing: bool,
    standing: bool,
    settings: bool,
    maximized: bool,
    detached: bool,
) -> Vec<pin_chrome::MenuRow> {
    let pause_on_minimize = bubble_pause_on_minimize(kind);
    let minimize_to = pin_minimize_to();
    bubble_menu_rows(kind, standing, settings)
        .iter()
        .map(|row| pin_chrome::MenuRow {
            label: bubble_menu_row_label(*row, playing, maximized),
            mark: bubble_menu_row_mark(*row, pause_on_minimize, minimize_to),
            disabled: *row == BubbleMenuRow::Detach && detached,
        })
        .collect()
}

/// Open bubble menu state: the chrome rows, the panel placed in window-relative px, the hovered
/// row index (`pin_chrome::menu_row_at`), and the DPI the layout/paint scale was computed at.
///
/// INVARIANT: a menu never survives hiding the bubble — cleared by `hide_pin_bubble`,
/// `show_pin_bubble`, `destroy_pin_bubble` and `hide_this_bubble_window`.
pub(super) struct BubbleMenu {
    pub(super) rows: Vec<pin_chrome::MenuRow>,
    pub(super) popup: pin_chrome::MenuPopup,
    pub(super) hover: Option<usize>,
    pub(super) dpi: u32,
}

/// Open bubble menu slot (`None` while closed); see `BubbleMenu`.
pub(super) static BUBBLE_MENU: Lazy<Mutex<Option<BubbleMenu>>> = Lazy::new(|| Mutex::new(None));

/// Place the menu panel at `point` in the `width x height` window rect
/// (`pin_chrome::menu_popup_from_point`), forcing `arrow = MenuArrow::None`: this menu has no
/// flyout/door rows (`bubble_menu_row_mark` never yields `MenuMark::Door`).
pub(super) fn bubble_menu_popup(
    point: (i32, i32),
    width: i32,
    height: i32,
    dpi: u32,
    rows: &[pin_chrome::MenuRow],
) -> pin_chrome::MenuPopup {
    let mut popup = pin_chrome::menu_popup_from_point(point, width, height, dpi, rows);
    popup.arrow = pin_chrome::MenuArrow::None;
    popup
}

/// Whether `BUBBLE_MENU` holds an open menu (poisoned lock -> false).
pub(super) fn bubble_menu_is_open() -> bool {
    BUBBLE_MENU
        .lock()
        .map(|menu| menu.is_some())
        .unwrap_or(false)
}

/// Open or move the bubble's menu at the cursor: build rows via `bubble_menu_chrome_rows`
/// (`standing=false`, `settings=true`), measure natural panel size in a large box, grow the window
/// to `max(side, panel.right) x max(side, panel.bottom)` clamped by `clamp_pinned_box`, place the
/// panel at `cursor - window origin` inside it, store `BUBBLE_MENU` (`hover: None`), clear
/// `BUBBLE_PRESS_FOCUSED`, `MoveWindow`, `SetCapture`, `render_pin_bubble`. Painted as a themed
/// popup (`pin_chrome::paint_menu_popup_at`), not a Shell menu.
///
/// A second right-click while open re-runs this at the new cursor (moves the panel), like
/// `pin_menu.rs::open_pin_menu`.
pub(super) unsafe fn open_bubble_menu(hwnd: HWND) {
    let Some(cursor) = cursor_screen_point() else {
        return;
    };
    let Some(origin) = window_origin(hwnd).map(|rect| (rect.0, rect.1)) else {
        return;
    };
    let dpi = dpi_at(cursor.0, cursor.1);
    let side = logical_px(dpi, PIN_BUBBLE_PIXELS).max(16);
    let rows = bubble_menu_chrome_rows(
        current_media_type(),
        bubble_is_playing(),
        false,
        true,
        false,
        // Same `is_detached()` flag `pin_menu.rs::pinned_menu_paint` passes: `Detach` is disabled
        // in both menus once this process is a standalone window.
        crate::app::detach::is_detached(),
    );

    // Natural size first in an oversized box at (0, side) (below the circle); the window grows to
    // hold circle + panel and the panel is re-placed inside that grown window.
    let natural = bubble_menu_popup((0, side), 10_000, 10_000, dpi, &rows);
    let width = side.max(natural.panel.right);
    let height = natural.panel.bottom.max(side);
    let grown = clamp_pinned_box(
        (origin.0, origin.1, origin.0 + width, origin.1 + height),
        dpi,
        &DESKTOPS,
    );
    let (x, y) = (grown.0, grown.1);
    let (width, height) = (grown.2 - grown.0, grown.3 - grown.1);
    let popup = bubble_menu_popup((cursor.0 - x, cursor.1 - y), width, height, dpi, &rows);

    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = Some(BubbleMenu {
            rows,
            popup,
            hover: None,
            dpi,
        });
    }
    // Clear the left-press focus latch: the open menu owns the next press (`bubble_menu_press`),
    // not a focus/restore click.
    BUBBLE_PRESS_FOCUSED.store(false, Ordering::Release);
    let _ = MoveWindow(hwnd, x, y, width, height, true);
    // Capture the pointer while the menu is up (as `pin_menu.rs::open_pin_menu` does): a press
    // anywhere lands on this window and `bubble_menu_press` dismisses the menu instead of the
    // press reaching the window behind.
    let _ = SetCapture(hwnd);
    render_pin_bubble(hwnd);
}

/// Close the bubble's menu if open: clear `BUBBLE_MENU`, release capture if held
/// (`release_pin_capture`), shrink the window back to `side x side` at its current origin, and
/// repaint. Returns whether a menu was open; the bubble stays visible.
pub(super) unsafe fn close_bubble_menu(hwnd: HWND) -> bool {
    let was_up = BUBBLE_MENU
        .lock()
        .map(|mut menu| menu.take().is_some())
        .unwrap_or(false);
    if !was_up {
        return false;
    }

    let (x, y) = window_origin(hwnd)
        .map(|rect| (rect.0, rect.1))
        .unwrap_or((0, 0));
    let dpi = dpi_at(x, y);
    let side = logical_px(dpi, PIN_BUBBLE_PIXELS).max(16);
    release_pin_capture(hwnd);
    let _ = MoveWindow(hwnd, x, y, side, side, true);
    render_pin_bubble(hwnd);
    true
}

/// Close the bubble's menu on the preview loop tick in answer to the hook's dismiss request
/// (`pin_menu.rs::take_pin_menu_dismiss` <-
/// `src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask`). Returns false when
/// `PIN_BUBBLE_HWND == 0` or no menu was open.
///
/// WHY: the bubble is `WS_EX_NOACTIVATE` until first pressed, and capture only routes a press
/// elsewhere to the foreground window; a press on another window (browser, desktop) may never
/// reach `pin_bubble_proc`. The hook poll sees every press and raises the dismiss request — the
/// bubble's half of `pin_menu.rs::take_pin_menu_dismiss`, alongside the card's own menu.
pub(super) unsafe fn close_pin_bubble_menu() -> bool {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return false;
    }
    close_bubble_menu(HWND(hwnd as *mut _))
}

/// Answer a left press while the bubble's menu is up (`pin_bubble_proc` `WM_LBUTTONDOWN`):
/// returns false when no menu is open, true when the press was consumed by the menu.
///
/// Row hit-test uses the stored `menu.popup`; `Separator` is a no-op keeping the panel up;
/// `PauseOnMinimize` toggles, rebuilds `menu.rows` and repaints, keeping the panel up; any other
/// row closes the menu first (`close_bubble_menu`) then runs `shared_menu_row_press` with
/// `bubble_to_taskbar` as the taskbar road. A press off all rows closes the menu and returns
/// true. A row hit records `pin_menu::note_pin_menu_pressed`.
pub(super) unsafe fn bubble_menu_press(hwnd: HWND, x: i32, y: i32) -> bool {
    if !bubble_menu_is_open() {
        return false;
    }

    // Hit-test the stored popup before closing: `close_bubble_menu` takes `BUBBLE_MENU` (and the
    // drawn panel) away.
    let row = BUBBLE_MENU.lock().ok().and_then(|menu| {
        let menu = menu.as_ref()?;
        let index = pin_chrome::menu_row_at(&menu.popup, x, y)?;
        bubble_menu_rows(current_media_type(), false, true)
            .get(index)
            .copied()
    });

    if row.is_some() {
        pin_menu::note_pin_menu_pressed();
    }

    // `bubble_menu_chrome_rows` maps `bubble_menu_rows` one-to-one in order, so a panel index
    // addresses this list. A rule is not a row a hand answers: a press on it is a no-op and the
    // panel stays up (`pin_menu.rs::card_menu_press`/`shared_menu_row_press` Separator arms).
    if row == Some(BubbleMenuRow::Separator) {
        return true;
    }

    // `PauseOnMinimize` is the one switch row answered in place: toggle the config
    // (`toggle_pause_on_minimize`), keep the panel up with the new check (the card's Shuffle row
    // answers the same way, `pin_menu.rs::toggle_pin_audio_shuffle`). Nothing is asked of the pin
    // now; `settle_bubble_playback` re-reads the switches on the next tick.
    if row == Some(BubbleMenuRow::PauseOnMinimize) {
        toggle_pause_on_minimize(current_media_type());
        // Rows are snapshotted in `BUBBLE_MENU` at open, so rebuild them here for the repaint
        // (`render_pin_bubble` paints `menu.rows`).
        let rows = bubble_menu_chrome_rows(
            current_media_type(),
            bubble_is_playing(),
            false,
            true,
            false,
            crate::app::detach::is_detached(),
        );
        if let Ok(mut menu) = BUBBLE_MENU.lock() {
            if let Some(menu) = menu.as_mut() {
                menu.rows = rows;
            }
        }
        render_pin_bubble(hwnd);
        return true;
    }

    close_bubble_menu(hwnd);
    // Remaining rows go through `shared_menu_row_press`; `ToTaskbar` is the one road overridden
    // here (`bubble_to_taskbar` moves an already-collapsed pin). A press off all rows has left the
    // menu (`close_bubble_menu` already put it away).
    if let Some(row) = row {
        shared_menu_row_press(
            row,
            || ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Bubble)),
            bubble_to_taskbar,
        );
    }
    true
}

/// Update `BUBBLE_MENU.hover` from the screen cursor converted to window-relative px (same frame
/// `open_bubble_menu` placed `menu.popup` in: `cursor_screen_point - window_origin`), repaint
/// when it changed, and return whether it changed (`WM_MOUSEMOVE` ignores the bool).
///
/// While the menu holds capture (`open_bubble_menu`) moves keep arriving even outside the window;
/// screen-cursor coordinates outside every row clear the wash so no stale hover remains
/// (`pin_menu.rs::refresh_pin_menu` does the same from the loop).
pub(super) unsafe fn bubble_menu_hover(hwnd: HWND) -> bool {
    let Some(cursor) = cursor_screen_point() else {
        return false;
    };
    let Some(origin) = window_origin(hwnd).map(|rect| (rect.0, rect.1)) else {
        return false;
    };
    let (x, y) = (cursor.0 - origin.0, cursor.1 - origin.1);

    let changed = BUBBLE_MENU
        .lock()
        .map(|mut menu| {
            let Some(menu) = menu.as_mut() else {
                return false;
            };
            let hover = pin_chrome::menu_row_at(&menu.popup, x, y);
            if hover == menu.hover {
                return false;
            }
            menu.hover = hover;
            true
        })
        .unwrap_or(false);

    if changed {
        render_pin_bubble(hwnd);
    }
    changed
}

/// True while `ask_the_pin_down` is inside `ShowWindow(SW_MINIMIZE)`, read by
/// `the_pin_is_being_put_down`.
///
/// GOTCHA: minimizing a hidden window shows it first, so the call can deliver `WM_SIZE` /
/// `SIZE_RESTORED` on the way down — exactly what a Shell restore sends. The flag lets
/// `pin_lifecycle.rs::the_pin_came_back` (from `window_proc.rs` `WM_SIZE`) and
/// `pin_film_host.rs::the_shell_brought_the_host_back` ignore this app's own ask and treat only
/// real restores as `PinCommand::CameBack`.
static ASKING_THE_PIN_DOWN: AtomicBool = AtomicBool::new(false);

/// Minimize `hwnd` (`ShowWindow(hwnd, SW_MINIMIZE)`) with `ASKING_THE_PIN_DOWN` set around the
/// call, so `the_pin_is_being_put_down()` suppresses restore detection for messages it delivers.
///
/// Only caller: `put_the_pins_window_in_the_taskbar` (minimizes the film host owning the pin's
/// chrome, or `pinned_window()`), which keeps the window's own taskbar button.
unsafe fn ask_the_pin_down(hwnd: HWND) {
    ASKING_THE_PIN_DOWN.store(true, Ordering::SeqCst);
    let _ = ShowWindow(hwnd, SW_MINIMIZE);
    ASKING_THE_PIN_DOWN.store(false, Ordering::SeqCst);
}

/// Whether `ask_the_pin_down` is minimizing right now: tells this app's own minimize apart from a
/// Shell restore in `pin_lifecycle.rs::the_pin_came_back` and
/// `pin_film_host.rs::{the_shell_brought_the_host_back, the_chrome_wears_the_pins_button}`.
pub(super) fn the_pin_is_being_put_down() -> bool {
    ASKING_THE_PIN_DOWN.load(Ordering::SeqCst)
}

/// Put an own-window pin away into the taskbar: hide band siblings (`hide_pinned_siblings`), then
/// minimize the window wearing the pin's taskbar button — the film host when
/// `pin_film_host::the_pins_chrome_is_owned()` (its owned pin window goes down with it and a
/// minimized pin over a host on screen would leave a film standing), else `pinned_window()`.
///
/// WHY minimize, not hide: `a_button_is_owed` returns false for `pin_is_its_own_window()`, so this
/// pin has no stand-in to wear a taskbar button; a hidden window has no button at all. Both roads
/// into a taskbar for such a pin (minimize button, bubble's `To Taskbar`) come here.
///
/// Before hiding siblings, take the still for the button: `film_host()` when the pin has one, else
/// the real pin window only if it is already down (`pin_lifecycle::the_pin_window_is_down`), via
/// `pin_film_host::keep_the_pins_picture_for_the_taskbar` (stills out of date + button holds the
/// app's own bitmap; `take_the_pins_picture` no-ops on a down window).
unsafe fn put_the_pins_window_in_the_taskbar() {
    // Take the button's still before the pin leaves the screen, of the film's thumbnail source
    // window via `PrintWindow` (fallback: host, then in-memory media): a picture of a window
    // already off screen is nothing, and a host's film is composed over its rows rather than in
    // them (`pin_film_host::keep_the_pins_picture_for_the_taskbar`).
    if let Some(host) = pin_film_host::film_host() {
        unsafe { pin_film_host::keep_the_pins_picture_for_the_taskbar(host) };
    } else if pin_is_its_own_window() {
        // Own-window pin reaching here from the bubble (its button is its own window's): the
        // picture was taken at collapse, the last moment it was on screen, so only the rest of the
        // call is owed — stills told out of date and the button told to hold the app's own bitmap
        // (`pin_film_host::keep_the_pins_picture_for_the_taskbar`).
        //
        // Only for a window already down (`pin_lifecycle::the_pin_window_is_down`): the direct
        // minimize road arrives with the window still on screen, where the Shell's own freeze is
        // the picture it has always used, so nothing is forced over it.
        if let Some(pin) = pin_real_window::real_pin_window() {
            if pin_lifecycle::the_pin_window_is_down(pin) {
                unsafe { pin_film_host::keep_the_pins_picture_for_the_taskbar(pin) };
            }
        }
    }

    hide_pinned_siblings();
    // Chrome owned by the film host: minimize the host, not the pin window. The host is the window
    // the Shell's taskbar button belongs to, and its owned pin window goes down with it; a
    // minimized pin over a host left on screen would be chrome gone and film left on the desktop
    // (`pin_film_host::own_the_pin_window`).
    let window = if pin_film_host::the_pins_chrome_is_owned() {
        pin_film_host::film_host().unwrap_or_else(pinned_window)
    } else {
        pinned_window()
    };
    ask_the_pin_down(window);
}

/// Put a collapsed pin away into the taskbar: hide the bubble first, then either minimize an
/// own-window pin (`put_the_pins_window_in_the_taskbar`; no stand-in) or fit the stand-in to the
/// preview picture captured at collapse
/// (`pin_taskbar_mirror::prepare_stand_in_for_taskbar_from_bubble`, using `PIN_PICTURE`) and show
/// it (`show_pin_taskbar`). The pin stays collapsed until restored.
///
/// WHY hide the bubble first: the stand-in/mirror must never adopt the bubble's square/menu-grown
/// rect (`pin_taskbar_mirror::mirror_source` refuses a showing bubble), and the hover picture is
/// `PIN_PICTURE` taken at collapse (`capture_pin_picture_before_collapse`), never the bubble.
pub(super) fn bubble_to_taskbar() {
    let its_own = pin_is_its_own_window();
    // Hide the bubble first so the stand-in/mirror never adopts its square/menu rect
    // (`pin_taskbar_mirror::mirror_source`).
    hide_pin_bubble();
    unsafe {
        if its_own {
            put_the_pins_window_in_the_taskbar();
            return;
        }
        pin_taskbar_mirror::prepare_stand_in_for_taskbar_from_bubble();
        show_pin_taskbar();
    }
}

/// Collapse the pin where `pin_minimize_to()` says: desktop bubble or taskbar stand-in.
/// Askers: caption/audio-card Minimize and `Win`+Down (`PinCommand::Minimize` ->
/// `pin_geometry.rs` command loop); a caller-named target uses `collapse_pin_to`/`collapse_pin_to_at`.
pub(super) fn collapse_pin() {
    collapse_pin_to(pin_minimize_to());
}

/// Collapse into `target`, anchored on the minimize button's box (`collapse_pin_to_at(target, None)`).
pub(super) fn collapse_pin_to(target: PinMinimizeTo) {
    collapse_pin_to_at(target, None);
}

/// Collapse the pin into `target`. `point` (screen px) centres the bubble where the asker named a
/// place (`To Bubble` menu row, `MinimizeToAt`) instead of the minimize button box. No-op without a
/// pin or when already `pin.collapsed`.
///
/// A collapsed pin is still a pin: previews stay held back and its playback is parked/released by
/// the tick's `settle_bubble_playback` under the `Preview Settings → Video|Audio → Pin Mode →
/// Pause on Minimize` switches (`pin_lifecycle.rs::pin_pause_video`, `pin_pause_audio`).
///
/// ORDER: anchor computed and `pin.collapsed = true` under one `pin_state()` guard; keyboard handed
/// back after the guard drops; then the `unsafe` collapse road (pictures -> hide -> stand-in).
/// Own-window pin going to `Taskbar` returns early through `put_the_pins_window_in_the_taskbar`.
pub(super) fn collapse_pin_to_at(target: PinMinimizeTo, point: Option<(i32, i32)>) {
    let anchor = {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if pin.collapsed {
            return;
        }

        // ORDER: `pinned_minimize_box` must run before `pin.collapsed = true` — it asks
        // `pin_lifecycle.rs::pin_shows_an_audio_card(pin)`, which requires `!pin.collapsed`. A named `point` becomes
        // the zero-size box `(x, y, x, y)` so `bubble_box` centres the circle on it.
        let anchor = match point {
            Some((x, y)) => (x, y, x, y),
            None => pinned_minimize_box(pin),
        };

        pin.collapsed = true;

        // Clear `pin_chrome_layout.rs::PinVolume::{open, dragging, held}`: a bubble has no bar/volume popup, and a pin
        // restored later must not bring the popup of the window the collapse took down.
        pin.volume.open = false;
        pin.volume.dragging = false;
        pin.volume.held = None;

        anchor
    };

    // Hand the keyboard back now: the collapsed window is not the user's window and the bubble
    // cannot take focus (`give_the_keyboard_back`).
    // ORDER: must run after the `pin_state()` guard above drops — `give_the_keyboard_back` locks
    // `PIN_STATE` itself, and `SetWindowLongPtrW`/`SetFocus` can synchronously re-enter this
    // thread's window procedure, which also locks it (non-reentrant mutex -> deadlock).
    give_the_keyboard_back(&Win32PinWindow);

    // ORDER: take pictures while windows are still on screen
    // (`pin_taskbar_mirror::keep_the_pin_for_the_taskbar` / `capture_pin_picture_before_collapse`,
    // `pin_film_host::take_the_pins_picture`), then `hide_pinned_windows`, then raise the chosen
    // stand-in (`pin_taskbar::show_pin_taskbar` vs `hide_pin_taskbar` + `present_pin_bubble_on` +
    // `grab_bubble_frame`).
    unsafe {
        // Own-window pin -> taskbar: minimize the window that wears the taskbar button
        // (`put_the_pins_window_in_the_taskbar`, shared with `bubble_to_taskbar`) and return before
        // the hide/bubble road below, which is for pins standing in the preview window.
        if pin_is_its_own_window() && target == PinMinimizeTo::Taskbar {
            put_the_pins_window_in_the_taskbar();
            return;
        }

        if target == PinMinimizeTo::Taskbar {
            // ORDER: `pin_taskbar_mirror::keep_the_pin_for_the_taskbar` takes the mirror + `PIN_PICTURE` while the
            // pin's windows are still up; after `hide_pinned_windows` there is nothing to picture.
            keep_the_pin_for_the_taskbar();
        } else if !pin_is_its_own_window() {
            // Bubble collapse in the preview window: capture `PIN_PICTURE` before hiding so
            // `bubble_to_taskbar` -> `pin_taskbar_mirror::prepare_stand_in_for_taskbar_from_bubble` fits the stand-in
            // to the preview's aspect.
            pin_taskbar_mirror::capture_pin_picture_before_collapse();
        }

        // GOTCHA: take the film host's picture on every collapse, not only for `Taskbar` — a pin
        // moved bubble -> taskbar later wears the host's button, whose hover still is this frame
        // (the last one on screen). `pin_film_host::take_the_pins_picture` no-ops if the host is already down.
        if let Some(host) = pin_film_host::film_host() {
            pin_film_host::take_the_pins_picture(host);
        } else if pin_is_its_own_window() {
            // Own-window pin with no host: its window wears the button and is hidden later by
            // `put_the_pins_window_in_the_taskbar`, whose `take_the_pins_picture` no-ops once the
            // window is down — so take the picture here while it is still visible.
            if let Some(pin) = pin_real_window::real_pin_window() {
                pin_film_host::take_the_pins_picture(pin);
            }
        }

        hide_pinned_windows();
        if target == PinMinimizeTo::Taskbar {
            show_pin_taskbar();
        } else {
            // Bubble target: `pin_taskbar::hide_pin_taskbar` stops the mirror registration and hides the
            // stand-in. A pin on the desktop is reached by the bubble, not by a taskbar button.
            hide_pin_taskbar();
            present_pin_bubble_on(&Win32PinWindow, anchor);

            // Grab the bubble still/fallback (`grab_bubble_frame`): acts only for `MediaType::Video`
            // (mpv screenshot else FFmpeg read of the file at the pin's playhead) and `MediaType::Pdf`
            // (page one via `grab_the_pages_first`); `NativeVideo` samples its frame from
            // `CURRENT_MEDIA`. `BUBBLE_FRAME` is also the `Video` ring colour and the fallback when
            // `bubble_stream` has no frame.
            grab_bubble_frame(bubble_box(anchor));
        }
    }
}

/// Ask for the collapsed bubble's still: clear `BUBBLE_FRAME` and `BUBBLE_FRAME_READY`, then (for
/// `Video` / `Pdf` only) spawn a short unnamed thread that fills the slot and sets
/// `BUBBLE_FRAME_READY`.
///
/// Arms: `MediaType::Video` (external player, no in-process frame) -> `screenshot_of_the_film`
/// (mpv only) else `grab_video_frame` (FFmpeg read at `pinned_playhead`); `MediaType::Pdf` -> page
/// one at bubble side (`grab_the_pages_first`, since `bubble_art` always reads `BUBBLE_FRAME` for
/// `Pdf`). Other kinds return early: `bubble_art` samples `CURRENT_MEDIA` (`bubble_thumbnail`),
/// uses its in-memory frame (`NativeVideo`) or draws a meter/mark (`Audio`, `Text`, ...).
///
/// WHY spawned: a grab is a process launch; the bubble goes up on the theme face until it lands.
/// CONTRACT: no lock is held across `thread::spawn` — kind, path, playhead and side are read one
/// ask at a time and the thread receives plain values. INVARIANT: the slot is cleared before the
/// ask, so a grab that never answers (no FFmpeg, unreadable file) leaves no frame of the previous
/// pin. Called once per bubble collapse (`collapse_pin_to_at`).
/// `#[cfg(test)]`: no process; the ask `(path, at, side)` goes to `NOTED_GRABS`.
pub(super) fn grab_bubble_frame(box_: ScreenRegion) {
    // INVARIANT: empty the slot + flag before the ask, so a grab that never answers cannot leave
    // the previous pin's frame in the bubble.
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = None;
    }
    BUBBLE_FRAME_READY.store(false, Ordering::Release);

    // Only `Video` and `Pdf` are grabbed. `Video`: an external player has no in-process frame
    // (`screenshot_of_the_film` for mpv, else `grab_video_frame`). `Pdf`: `bubble_art` always reads
    // `BUBBLE_FRAME` for `Pdf` (in Full Mode `CURRENT_MEDIA` is `media_data::a_documents_media`'s 1x1
    // placeholder; in Preview Mode the raster is at the pin's box), so page one is rendered fresh.
    // Every other kind samples `CURRENT_MEDIA` (`bubble_thumbnail`) or draws a mark.
    let kind = current_media_type();

    if !matches!(kind, Some(MediaType::Video) | Some(MediaType::Pdf)) {
        return;
    }

    let Some((path, _)) = pinned_media_owner() else {
        return;
    };

    let at = pinned_playhead().unwrap_or(0.0);
    let side = bubble_side(box_);

    // Test build starts no process (same rule as `mpv_ipc::deliver`): record `(path, at, side)` in
    // `NOTED_GRABS` and return; the slot stays cleared.
    #[cfg(test)]
    if let Ok(mut noted) = NOTED_GRABS.lock() {
        noted.push((path, at, side));
        return;
    }

    let a_page = kind == Some(MediaType::Pdf);

    std::thread::spawn(move || {
        let pixels = if a_page {
            // `Pdf`: render page one from the file at bubble size (`grab_the_pages_first`); a
            // previous film's frame is not this pin's picture.
            grab_the_pages_first(side)
        } else {
            // `Video`: ask the live player first — `screenshot_of_the_film` answers Some only for
            // mpv with a held IPC pipe (`VideoRoute::Mpv`, `VIDEO_PID != 0`), avoiding a second
            // decode and an `ffmpeg` launch (`mpv_ipc::screenshot_to_file`); otherwise (ffplay,
            // mpv without pipe, screenshot failure) read one frame from the file (`grab_video_frame`).
            screenshot_of_the_film(&path, side).or_else(|| grab_video_frame(&path, at, side))
        };

        if let Some(pixels) = pixels {
            if let Ok(mut frame) = BUBBLE_FRAME.lock() {
                *frame = Some(BubbleFrame { pixels, side });
            }
        }

        BUBBLE_FRAME_READY.store(true, Ordering::Release);
    });
}

/// Render page one of the pinned document at `side × side` (then cover-cropped by `bubble_thumbnail`).
///
/// `bubble_art` paints `MediaType::Pdf` only from `BUBBLE_FRAME`, never from `CURRENT_MEDIA`: in
/// Full Mode the pinned media is `media_data::a_documents_media`'s 1x1 placeholder (Chromium covers the band);
/// in Preview Mode its raster is at the pin's box, not bubble size. Runs on `grab_bubble_frame`'s
/// thread; `None` if no pinned path or the reader fails.
pub(super) fn grab_the_pages_first(side: u32) -> Option<Vec<u8>> {
    let path = pinned_path()?;
    // `crate::engines::pdf_viewer::viewer_pdf_for` returns the file itself for a PDF, else the cached whole PDF an engine
    // converted (the file Chromium opens); `Windows.Data.Pdf` can only read page one of that one.
    let path = crate::engines::pdf_viewer::viewer_pdf_for(&path).unwrap_or(path);

    // GOTCHA: `Windows.Data.Pdf` needs a COM apartment; this spawned thread has none. Same call a
    // hover/pin loader makes before its first read (`pdf_preview::initialize_apartment`, MTA).
    pdf_preview::initialize_apartment();

    let (pixels, width, height) = pdf_preview::render_first_page(&path, side, side)?;

    let media = static_image_media(
        Arc::new(ImageFrame::new(pixels, width, height, 0)),
        MediaType::Pdf,
    );

    bubble_thumbnail(&media, side)
}

/// Store `pixels` (BGRA, `side × side`) in `BUBBLE_FRAME` as the bubble's fallback/still frame.
///
/// Called by `bubble_stream::settle` when a playing stream stops: the paused frame is newer than
/// the collapse grab and also becomes the `Video` ring colour. Without it, letting the film go
/// again would show the collapse second until the new read's first frame lands.
pub(super) fn keep_bubble_frame(pixels: &[u8], side: u32) {
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = Some(BubbleFrame {
            pixels: pixels.to_vec(),
            side,
        });
    }
}

/// `#[cfg(test)]` log of `grab_bubble_frame` asks as `(path, playhead_secs, side)` (`Video`/`Pdf`).
#[cfg(test)]
static NOTED_GRABS: Mutex<Vec<(PathBuf, f64, u32)>> = Mutex::new(Vec::new());

/// Drain the grabs noted so far (see `NOTED_GRABS`).
#[cfg(test)]
pub(super) fn take_noted_grabs() -> Vec<(PathBuf, f64, u32)> {
    NOTED_GRABS
        .lock()
        .map(|mut noted| std::mem::take(&mut *noted))
        .unwrap_or_default()
}

/// FFmpeg fallback for a `Video` bubble still: one frame at `at` secs, cover-scaled + centre-cropped
/// to `side × side` BGRA, 3 s bound (`grab_a_frame`; same cover/crop rule as `bubble_thumbnail`).
pub(super) fn grab_video_frame(path: &Path, at: f64, side: u32) -> Option<Vec<u8>> {
    grab_a_frame(path, at, (side, side), Duration::from_secs(3))
}

/// Ask the live mpv player for a screenshot of the current frame, cover-cropped to `side × side`
/// BGRA; `None` unless `VIDEO_PID != 0`, `mpv_ipc::answers_properties(pid)` holds, and
/// `video_route(path) == VideoRoute::Mpv` (ffplay has no pipe).
///
/// WHY: mpv already has the decoded frame; `screenshot-to-file` avoids a second decode and an
/// `ffmpeg` launch. PNG is the only form the pipe hands a picture over in; it is written under
/// `crate::engines::document_cache::temp_folder()/bubble` (`screenshot_path`), polled up to
/// `SCREENSHOT_WAIT`, then scaled/cropped here with the same cover arithmetic as `bubble_thumbnail`
/// (keep the two in sync).
pub(super) fn screenshot_of_the_film(path: &Path, side: u32) -> Option<Vec<u8>> {
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    if pid == 0 || !mpv_ipc::answers_properties(pid) || video_route(path) != VideoRoute::Mpv {
        return None;
    }

    let file = screenshot_path(path, pid);
    let _ = std::fs::remove_file(&file);
    if !mpv_ipc::screenshot_to_file(pid, &file) {
        return None;
    }

    // GOTCHA: `screenshot_to_file` sends an async command and returns before mpv writes the file:
    // poll `fs::read` until it succeeds (deadline `SCREENSHOT_WAIT`, interval `SCREENSHOT_POLL`). A
    // read can still catch a partial write; the PNG header + `decode_png` below reject it (bubble
    // keeps its still) instead of retrying.
    let deadline = Instant::now() + SCREENSHOT_WAIT;
    let bytes = loop {
        if let Ok(bytes) = std::fs::read(&file) {
            break bytes;
        }
        if Instant::now() >= deadline {
            return None;
        }
        std::thread::sleep(SCREENSHOT_POLL);
    };
    let _ = std::fs::remove_file(&file);

    // GOTCHA: a newly created empty/partial file reads Ok; require the 8-byte PNG signature and
    // let `decode_png` reject truncated bytes (both -> None -> bubble keeps its still).
    if bytes.len() < 8 || &bytes[..8] != b"\x89PNG\r\n\x1a\n" {
        return None;
    }

    let picture = decode_png(&bytes)?.to_rgba8();
    let (width, height) = picture.dimensions();
    if width == 0 || height == 0 {
        return None;
    }

    // Cover-scale + centre-crop, same arithmetic as `bubble_thumbnail` (keep in sync).
    let scale = (side as f32 / width as f32).max(side as f32 / height as f32);
    let scaled_width = ((width as f32 * scale).round() as u32).max(side);
    let scaled_height = ((height as f32 * scale).round() as u32).max(side);
    let scaled = resize_rgba_image(&picture, scaled_width, scaled_height);
    let cropped = image::imageops::crop_imm(
        &scaled,
        (scaled_width - side) / 2,
        (scaled_height - side) / 2,
        side,
        side,
    )
    .to_image();

    let mut out = Vec::with_capacity(side as usize * side as usize * 4);
    for pixel in cropped.pixels() {
        out.extend_from_slice(&[pixel[2], pixel[1], pixel[0], pixel[3]]);
    }

    Some(out)
}

/// Screenshot file poll bound and interval (`screenshot_of_the_film`).
/// UNIT: `SCREENSHOT_WAIT` 3 s (100x the ~30 ms measured on mpv 0.41.0 for a 4K PNG);
/// `SCREENSHOT_POLL` 10 ms. A bound, not a budget: past it the player is treated as not answering.
const SCREENSHOT_WAIT: Duration = Duration::from_secs(3);
const SCREENSHOT_POLL: Duration = Duration::from_millis(10);

/// Screenshot file under `crate::engines::document_cache::temp_folder()/bubble`:
/// `shot-<player_pid>-<hash>.png`, where hash is `crate::cache::StableHasher` over the lowercase
/// path — unique per player and file.
fn screenshot_path(path: &Path, pid: u32) -> PathBuf {
    let mut hasher = crate::cache::StableHasher::new();
    std::hash::Hash::hash(&path.to_string_lossy().to_lowercase(), &mut hasher);
    let stamp = std::hash::Hasher::finish(&hasher);

    crate::engines::document_cache::temp_folder()
        .join("bubble")
        .join(format!("shot-{pid}-{stamp:016x}.png"))
}

/// Run FFmpeg for one frame of `path` at `at` secs, cover-scaled + centre-cropped to `width × height`
/// as raw BGRA on stdout; `None` on spawn failure, timeout or short output.
///
/// The external player's picture is on screen and nowhere else (the media engine keeps its frame in
/// memory), so the file is decoded at `at`. `-pix_fmt bgra` is named explicitly because that is the
/// preview's own frame format (no encode/decode across the process boundary).
///
/// GOTCHA: the cover is cut in square-pixel space. `force_original_aspect_ratio=increase` alone
/// weighs a frame in its own SAR (a 9:16-pixel film is portrait before the cover); `reset_sar=true`
/// normalises while the scale is proportional, so one scale covers and squares and the following
/// `crop` takes the centre. Measured on a 1080x1080 frame with SAR 9:16: `s:100x178 sar:1/1` then
/// `s:100x100 sar:1/1`; normalising first cost a second scale.
///
/// CONTRACT: `bound` is enforced by `video_probe::wait_bounded` (kills the child at deadline);
/// timeout and an unreadable file both answer `None` (bubble keeps its painted face). Child is
/// started hidden and adopted into the job object (`engine_processes::{hidden_command, adopt}`), so
/// a crash mid-grab leaves no `ffmpeg` behind.
///
/// GOTCHA: stdout is drained on a reader thread before waiting. A frame larger than the pipe buffer
/// (a bubble at high DPI is tens of KB) would block the child mid-write while `wait_bounded` waits
/// and kills it; reading concurrently lets the child finish and exit. Answer is the first
/// `width * height * 4` bytes.
pub(super) fn grab_a_frame(
    path: &Path,
    at: f64,
    (width, height): (u32, u32),
    bound: Duration,
) -> Option<Vec<u8>> {
    let expected = width as usize * height as usize * 4;
    if expected == 0 {
        return None;
    }

    let mut command = engine_processes::hidden_command(
        crate::formats::codecs::ffmpeg_program()
            .unwrap_or_else(|| std::path::PathBuf::from("ffmpeg")),
    );
    command
        .arg("-v")
        .arg("error")
        .arg("-nostdin")
        .arg("-ss")
        .arg(format!("{at:.3}"))
        .arg("-i")
        .arg(path)
        .arg("-frames:v")
        .arg("1")
        .arg("-vf")
        // GOTCHA: `reset_sar=true` normalises SAR while `increase` scales proportionally, so the
        // cover and crop are computed in square-pixel space (see `grab_a_frame`).
        .arg(format!(
            "scale={width}:{height}:force_original_aspect_ratio=increase:reset_sar=true,crop={width}:{height}"
        ))
        .arg("-f")
        .arg("rawvideo")
        .arg("-pix_fmt")
        .arg("bgra")
        .arg("-")
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null());

    let mut child = command.spawn().ok()?;
    let _ = engine_processes::adopt(child.id());

    // GOTCHA: drain stdout concurrently; waiting first would deadlock a child writing more than
    // the pipe buffer (see `grab_a_frame`).
    let mut stdout = child.stdout.take()?;
    let reader = std::thread::spawn(move || {
        use std::io::Read;

        let mut bytes = Vec::new();
        let _ = stdout.read_to_end(&mut bytes);
        bytes
    });

    let landed = video_probe::wait_bounded(child, bound);
    let bytes = reader.join().unwrap_or_default();

    // `landed?` first: a timed-out grab answers `None` even if the reader collected bytes before
    // the kill.
    landed?;
    (bytes.len() >= expected).then(|| bytes[..expected].to_vec())
}

/// Screen box of the pin's minimize button — the anchor `collapse_pin_to_at` centres the bubble on.
///
/// Audio card (`pin_lifecycle.rs::pin_shows_an_audio_card`): the card's Minimize window button in
/// its top margin (`audio_preview::control_box`); its hit box reaches the window's top edge, but
/// its centre lies in the right/top halves rather than the corner — the card packs buttons from
/// the right as Close, Minimize, Detach, Always On Top
/// (`src/text/audio_preview/page.rs::window_button_boxes`), so Close holds the corner. Other pins:
/// the caption's `CaptionButton::Minimize` box
/// from `pin_chrome::button_boxes` (strip height `pin.caption`), not the window corner — buttons are
/// packed from the right as Close, Maximize, Minimize, so the corner is Close and a non-maximizable
/// pin shifts Minimize right. Falls back to `pin.window_box()` when the caption is too narrow to
/// keep Minimize.
pub(super) fn pinned_minimize_box(pin: &PinnedPreview) -> ScreenRegion {
    let window = pin.window_box();

    if pin_shows_an_audio_card(pin) {
        let (width, _) = pin.window_size();
        if let Some(box_) = audio_preview::control_box(
            CardControl::Minimize,
            width as u32,
            pin.dpi,
            pinned_audio_options(pin),
            true,
        ) {
            return (
                window.0 + box_.left,
                window.1 + box_.top,
                window.0 + box_.right,
                window.1 + box_.bottom,
            );
        }
    }

    let caption = pin.caption;

    // `full_mode_offered` is passed `false`: `FullMode` sits left of `OpenWith` in
    // `caption_button_kinds` and `button_boxes` keeps a right-hand suffix, so it cannot move or
    // drop Minimize.
    let minimize = pin_chrome::button_boxes(
        window.2 - window.0,
        caption,
        pin.dpi,
        pin.frame != PinFrame::None,
        false,
    )
    .into_iter()
    .find(|button| button.kind == pin_chrome::CaptionButton::Minimize);

    // `button_boxes` drops buttons from the left when the caption is too narrow (and returns empty
    // at `capacity == 0`); with no Minimize the window's own box is the anchor.
    let Some(button) = minimize else {
        return window;
    };

    (
        window.0 + button.rect.left,
        window.1 + button.rect.top,
        window.0 + button.rect.right,
        window.1 + button.rect.bottom,
    )
}

/// Why the pin is being restored; only `Pressed` also gets it the front and keyboard
/// (`pin_model.rs::pin_take_focus` in `restore_pin`).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum PinRestore {
    /// Press on the stand-in (bubble or taskbar button): the hand is in the pin's window, so
    /// `restore_pin` gives it front + keyboard (`pin_model.rs::pin_take_focus`).
    Pressed,
    /// Pin key pressed while the listing holds the keyboard: restore without taking focus; the
    /// held listing pick (`pin_bubble_pick` in `event_loop.rs`) is swapped in after the restore.
    Key,
    /// `Pin Mode → Update Preview → Move to Top` update named a file: restore on it without touching
    /// focus (the user is walking the listing); `bring_a_put_away_pin_back` asks the raise afterwards
    /// (`raise_pinned_preview`).
    Update,
    /// Shell restored the minimized own-window pin (`the_pin_came_back` -> `PinCommand::CameBack`):
    /// follow with state + parked playback; no `pin_take_focus` (no foreground/focus steal).
    TheShell,
}

/// Restore the collapsed pin: clear `pin.collapsed` + `bubble_run`, hide the stand-in, show the
/// window (placed beside the bubble if `PIN_BUBBLE_CARRIED` and not from taskbar), re-place media
/// siblings / re-show the engine page, bring the film host back and drop forced stills. Parked
/// playback is put back by this tick's `settle_bubble_playback`. No-op unless `pin.collapsed`.
///
/// Only `PinRestore::Pressed` takes front + keyboard (`pin_model.rs::pin_take_focus`).
pub(super) fn restore_pin(window: &dyn PinWindow, asked_for: PinRestore) {
    // ORDER: read `pin_taskbar::pin_taskbar_is_showing()` before `pin_taskbar::hide_minimized_pin()` hides the stand-in.
    // From the taskbar: restore at the stored box (no bubble to place beside).
    let from_taskbar = pin_taskbar_is_showing();

    {
        let Some(mut pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin_mut() else {
            return;
        };
        if !pin.collapsed {
            return;
        }

        pin.collapsed = false;
        // Clear `bubble_run` (set by `pin_playback.rs::toggle_pinned_by_key` on a bubble press): a pin up again is
        // governed by the `Pause on Minimize` switches, not the hand's bubble claim.
        pin.bubble_run = false;

        // GOTCHA: an unmoved bubble must not re-place the window beside itself — each
        // collapse/restore would walk the window sideways (`PIN_BUBBLE_CARRIED` is set only by a
        // drag, `drag_pin_bubble`). A carried bubble is the hand's chosen place, so the window is
        // placed beside it (`placed_pin_box`).
        if !from_taskbar && PIN_BUBBLE_CARRIED.load(Ordering::Acquire) {
            if let Some(window) = placed_pin_box(pin, &DESKTOPS) {
                pin.content = content_box_of(
                    window,
                    pin.dpi,
                    pin.transport_bar,
                    pin.overlay,
                    pin.caption,
                    // Pass the playlist band height so `pin_input.rs::content_box_of` subtracts it: the band is
                    // window rows below the card, not content (else the card is sized to include
                    // its own playlist rows).
                    pin_playlist::playlist_rows(pin),
                );
                // Re-seat zoom on the newly placed box: a notch grows about the current box's
                // centre, and the restore box differs from the collapse box (`PinZoom::reseat`).
                if let Some(zoom) = pin.zoom.as_mut() {
                    zoom.reseat(pin.content);
                }
            }
        }
        // INVARIANT: every restore clears `PIN_BUBBLE_CARRIED` (the bubble is hidden right after);
        // otherwise a later collapse/restore would place the window beside the hidden bubble again.
        PIN_BUBBLE_CARRIED.store(false, Ordering::Release);
    }

    hide_minimized_pin();

    unsafe {
        let hwnd = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
        if !hwnd.is_invalid() {
            // `pin_lifecycle.rs::show_pinned_window` places the window in `band_place()`: topmost
            // only when `pin_holds_the_front()` (Always On Top / `PIN_FOLLOWING_BAND`) or a held
            // band (`PIN_BAND_HELD`, `PIN_STEP_BAND_HELD`). For `Pressed`,
            // `pin_model.rs::pin_take_focus` below activates the window (already the front) without
            // leaving an Always-On-Top-off pin in the topmost band over the user's work.
            show_pinned_window(hwnd);
            // `Pressed` only: `pin_model.rs::pin_take_focus` gives the window the foreground + focus. With
            // `Always On Top` off this is what puts it over the window that was in front — an
            // activated window outranks a merely raised one. Other restores keep the user's
            // keyboard where it is.
            if asked_for == PinRestore::Pressed {
                pin_take_focus(hwnd, window);
            }
        }
    }

    // Engine-drawn pages (`EngineSvg`/`EngineFont`): ask the browser again with
    // `webview_preview::show` (the hover road). Every other kind:
    // `pin_lifecycle.rs::place_pinned_siblings()` re-places the PDF viewer, the Video/Model sibling
    // (`ensure_pinned_sibling_box`) and the page thumbnail registration.
    if let Some((path, _)) = pinned_media_owner() {
        let kind = CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| media.as_ref().map(|media| media.media_type));
        if matches!(
            kind,
            Some(MediaType::EngineSvg) | Some(MediaType::EngineFont)
        ) {
            if let Some(content) = pinned_content() {
                webview_preview::show(
                    &path,
                    webview_preview::Area {
                        x: content.0,
                        y: content.1,
                        width: (content.2 - content.0).max(1),
                        height: (content.3 - content.1).max(1),
                    },
                    engine_background(&path),
                );
            }
        } else {
            place_pinned_siblings();
        }
    }

    // Film host pins: collapse hid the host, so restore must show it
    // (`pin_film_host::bring_the_film_back`: un-iconics, sets host + DWM thumbnail source visible,
    // drops the forced still and forgets `PIN_PICTURE`).
    unsafe { pin_film_host::bring_the_film_back() };

    // Own-window pin: its window wears the taskbar button — drop the forced still
    // (`pin_taskbar::the_buttons_still_is_the_apps_own(pin, false)`) and the stored `PIN_PICTURE`
    // (`pin_taskbar_mirror::forget_the_pin_picture`), or the hover stays frozen now that the window is live.
    if pin_is_its_own_window() {
        if let Some(pin) = pin_real_window::real_pin_window() {
            unsafe { pin_taskbar::the_buttons_still_is_the_apps_own(pin, false) };
        }
        pin_taskbar_mirror::forget_the_pin_picture();
    }
}

/// Parked playback of the collapsed pin (`pin.bubble_pause`), if any (see `BubblePause`).
pub(super) fn pin_bubble_pause() -> Option<BubblePause> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    pin.bubble_pause
}

/// Write `pin.bubble_pause` under the pin lock; no-op without a pin.
pub(super) fn update_pin_bubble_pause(park: Option<BubblePause>) {
    with_pin(|pin| pin.bubble_pause = park);
}

/// Reconcile a collapsed pin's playback with the `Pause on Minimize` switches
/// (`Preview Settings → Video|Audio → Pin Mode`; `pin_lifecycle.rs::pin_pause_video` /
/// `pin_pause_audio`).
///
/// Collapsed: if nothing is parked and `bubble_run` is false, park what plays
/// (`bubble_playback_to_park` -> `pin.bubble_pause`). Restored: put the park back
/// (`put_back_bubble_playback`) and clear it.
///
/// INVARIANT: switches are re-read every tick, so turning one on while collapsed parks on the next
/// tick; turning one off does NOT unpark — a park is released only when the pin is up again, so no
/// player starts beside the bubble. A bubble press (`pin_playback.rs::toggle_pinned_by_key`) sets
/// `bubble_run` and the switches stand down until restore.
///
/// Runs on the preview loop tick (`event_loop.rs::run_preview_window`) because `audio_started` /
/// `audio_start_offset` (the FFmpeg sound clock, `audio_engine.rs::audio_clock`), `CURRENT_MEDIA` and the
/// `video_player` session belong to that thread.
pub(super) fn settle_bubble_playback(
    audio_started: &mut Option<Instant>,
    audio_start_offset: &mut f64,
) {
    let (collapsed, parked, taken_over) = {
        let Some(pinned) = pin_state() else {
            return;
        };
        let Some(pin) = pinned.pin() else {
            return;
        };

        (pin.collapsed, pin.bubble_pause, pin.bubble_run)
    };

    if collapsed {
        // Already parked or claimed by a bubble press (`bubble_run`): do not re-park — the hand
        // asked for this state, so the switches stand down until restore (`pin_playback.rs::toggle_pinned_by_key`).
        if parked.is_some() || taken_over {
            return;
        }

        if let Some(park) = bubble_playback_to_park(audio_started, audio_start_offset) {
            update_pin_bubble_pause(Some(park));
        }
    } else if let Some(park) = parked {
        put_back_bubble_playback(park, audio_started, audio_start_offset);
        update_pin_bubble_pause(None);
    }
}

/// Park the playing media behind its kind's `Pause on Minimize` switch; `None` if nothing plays or
/// the switch is off. `Video` -> `BubblePause::Player(playhead)`, `NativeVideo` -> `Engine`; `Audio`
/// ffplay -> `Player(secs)` after killing the process, engine -> `Engine` after `set_paused(true)`.
pub(super) fn bubble_playback_to_park(
    audio_started: &mut Option<Instant>,
    audio_start_offset: &mut f64,
) -> Option<BubblePause> {
    let kind = current_media_type()?;

    match kind {
        MediaType::NativeVideo | MediaType::Video if pin_pause_video() => {
            let (path, content, transport, _) = pinned_playback_state()?;

            // Not playing -> nothing to park: a film paused from the bar before collapse keeps its
            // own `transport.paused_at`; restore must not resume it.
            if !pin_is_playing(&transport) {
                return None;
            }

            let playhead = pin_playhead(&transport).unwrap_or(0.0);
            toggle_pinned_playback(&path, content, transport);

            Some(match kind {
                MediaType::NativeVideo => BubblePause::Engine,
                _ => BubblePause::Player(playhead),
            })
        }
        MediaType::Audio if pin_pause_audio() => {
            // Audio ffplay route: `CURRENT_MEDIA.video_process.is_some()`. Park = kill the player
            // (`kill_player_process`) and record the clock second first (`audio_engine.rs::audio_clock`), because
            // the clock dies with the player; restore starts a new player at that second
            // (`put_back_bubble_playback`). Engine route below: `set_paused(true)`.
            let playing = CURRENT_MEDIA
                .lock()
                .ok()
                .and_then(|media| media.as_ref().map(|media| media.video_process.is_some()))
                .unwrap_or(false);

            if playing {
                let (path, _) = pinned_media_owner()?;
                // No paused check needed: a key-paused ffplay sound was killed by
                // `pin_playback.rs::toggle_pinned_audio`, so `video_process` is `None` and `playing` is false.
                let played = audio_clock(&path, *audio_started, *audio_start_offset, None)
                    .0
                    .unwrap_or(0.0);

                if let Ok(mut current) = CURRENT_MEDIA.lock() {
                    if let Some(media) = current.as_mut() {
                        kill_player_process(media);
                    }
                }
                // Stop the app clock (`*audio_started = None`) with the player: left set,
                // `audio_engine.rs::audio_clock` keeps advancing and the card would read as playing under the bubble.
                *audio_started = None;

                Some(BubblePause::Player(played))
            } else if video_player::is_playing() && !video_player::is_paused() {
                // Engine already paused -> do not park (`BubblePause::Engine` on restore would
                // resume a sound the user paused); same rule `pin_playback.rs::toggle_pinned_audio`
                // reads via `audio_engine.rs::a_sound_that_is_held`.
                video_player::set_paused(true);

                Some(BubblePause::Engine)
            } else {
                None
            }
        }
        _ => None,
    }
}

/// Undo `bubble_playback_to_park`: resume what the park held, matched on current media kind + park.
///
/// Video (`Video`/`NativeVideo`): if `!pin_is_playing(&transport)`, `pin_playback.rs::toggle_pinned_playback` tells
/// the engine to resume (`set_paused(false)` + `released`) or the player to go on (mpv pipe / ffplay
/// key, relaunch fallback). Audio `Engine`: `video_player::set_paused(false)`. Audio `Player(from)`:
/// `audio_engine.rs::start_audio_playback(&path, media, from)` and arm `audio_started`/`audio_start_offset` so the
/// card clock resumes at `from`, not 0 or the restore instant.
pub(super) fn put_back_bubble_playback(
    park: BubblePause,
    audio_started: &mut Option<Instant>,
    audio_start_offset: &mut f64,
) {
    match (current_media_type(), park) {
        (Some(MediaType::Video) | Some(MediaType::NativeVideo), _) => {
            if let Some((path, content, transport, _)) = pinned_playback_state() {
                if !pin_is_playing(&transport) {
                    toggle_pinned_playback(&path, content, transport);
                }
            }
        }
        (Some(MediaType::Audio), BubblePause::Engine) => video_player::set_paused(false),
        (Some(MediaType::Audio), BubblePause::Player(from)) => {
            if let Some((path, _)) = pinned_media_owner() {
                if let Ok(mut current) = CURRENT_MEDIA.lock() {
                    if let Some(media) = current.as_mut() {
                        if start_audio_playback(&path, media, from) && media.video_process.is_some()
                        {
                            *audio_started = Some(Instant::now());
                            *audio_start_offset = from;
                        }
                    }
                }
            }
        }
        _ => {}
    }
}

/// Box for the restored pin's window: `layout.rs::compute_mouse_layout` at the bubble's centre (else the
/// cursor), sized to `pin.window_box()` (media + caption + transport + playlist band), on the
/// display at that anchor (`displays.rs::display_at`) and clamped to its work area keeping the window's own
/// size (a too-big window sits at the work-area edge rather than shrinking).
///
/// `HoverPlacement`: `orig_dims` = window size, `preview_scale = Percent(100)`, `avoid = None` (a
/// bubble is on no filename, so only `POINTER_STANDOFF_PIXELS` clearance applies), `follow_cursor`
/// from `CONFIG`. Returns `None` when `pin.restore.is_some()` (maximized pin: not re-placed, it goes
/// back exactly as it went down) or when no anchor/layout exists.
///
/// `displays` is a parameter so tests drive it with `displays.rs::RecordedDisplays`; the anchor's
/// display is the one the window must land on (e.g. a bubble at a monitor edge).
pub(super) fn placed_pin_box(pin: &PinnedPreview, displays: &dyn Displays) -> Option<ScreenRegion> {
    if pin.restore.is_some() {
        return None;
    }

    let window = pin.window_box();
    let width = (window.2 - window.0).max(1);
    let height = (window.3 - window.1).max(1);

    let (anchor_x, anchor_y) = pin_bubble_centre().or_else(cursor_screen_point)?;
    let display = displays::display_at(displays, anchor_x, anchor_y);
    let bounds = display.work_area;
    let dpi = display.dpi;

    let layout = compute_mouse_layout(
        anchor_x,
        anchor_y,
        HoverPlacement {
            orig_dims: (width as u32, height as u32),
            avoid: None,
            follow_cursor: CONFIG
                .lock()
                .map(|config| config.follow_cursor)
                .unwrap_or(true),
            bypass_placement: false,
            preview_scale: PreviewScale::Percent(100),
            at_the_pointer_corner: false,
        },
        bounds,
        dpi,
    )?;

    let x = layout
        .pos_x
        .clamp(bounds.left, (bounds.right - width).max(bounds.left));
    let y = layout
        .pos_y
        .clamp(bounds.top, (bounds.bottom - height).max(bounds.top));

    Some((x, y, x + width, y + height))
}

/// Centre of the bubble window while one is up (`PIN_BUBBLE_HWND != 0` and `window_origin` Ok);
/// `None` otherwise. Caller: `placed_pin_box`.
/// GOTCHA: `window_origin` is the whole window rect — while the menu is open the window is grown
/// to hold the panel (`open_bubble_menu`), so this is the circle's centre only with the menu closed.
pub(super) fn pin_bubble_centre() -> Option<(i32, i32)> {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return None;
    }

    let (left, top, width, height) = window_origin(HWND(hwnd as *mut _))?;
    Some((left + width / 2, top + height / 2))
}

/// Hide the pin's preview window, its real window, owned popups and band siblings
/// (`hide_pinned_siblings`). Callers: `collapse_pin_to_at`, `pin_lifecycle.rs::hide_pin_windows`
/// (pin teardown). Does NOT hide the bubble/taskbar stand-ins (`hide_minimized_pin` does).
pub(super) unsafe fn hide_pinned_windows() {
    pin_lifecycle::cancel_deferred_preview_hide();
    let hwnd = HWND(PREVIEW_HWND.load(Ordering::SeqCst) as *mut _);
    if !hwnd.is_invalid() {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }

    // A pin standing in its own window (`pin_is_its_own_window`) has a second top-level window:
    // `pin_real_window::hide_real_pin_window` hides it too (kept, not destroyed), or it stays on
    // screen after the pin is put away.
    pin_real_window::hide_real_pin_window();

    // GOTCHA: caption popup, tooltip popup and info panel are top-level windows owned by the pin's
    // window (`the_caption_popup_at`, `the_tooltip_popup_at`, `pin_info_panel`), not children of it;
    // Win32 does not hide owned windows when the owner hides, so each is hidden explicitly here.
    // Child strips go off screen with the pin's visibility; left to the paint road these stand
    // until the next pin paints.
    pin_chrome_strips::hide_the_caption_popup();
    pin_chrome_strips::hide_the_tooltip_popup();
    pin_info_panel::hide();

    hide_pinned_siblings();
}

/// Hide what stands in a pin's band — the external player's window over a film, the film host that
/// draws a hosted film, the browser window over a page (`webview_preview`) — but not the preview
/// window or the real pin window; callers hide or minimize those themselves.
///
/// Callers: `hide_pinned_windows` and `put_the_pins_window_in_the_taskbar`. On the latter, the
/// window the pin stands in is the one minimized and it keeps the taskbar button; a hidden window
/// has none, so hiding that window too would lose the pin from screen and taskbar (`collapse_pin_to`).
pub(super) unsafe fn hide_pinned_siblings() {
    let video = VIDEO_HWND.load(Ordering::SeqCst);
    if video != 0 {
        let _ = ShowWindow(HWND(video as *mut _), SW_HIDE);
    }

    // GOTCHA: the film host is a top-level desktop window that owns the pin's chrome, so hiding the
    // pin's window does not hide it; `pin_film_host::the_pins_chrome_is_owned` tests for it, and
    // the hide also takes `pin_film_thumbnail`'s source invisible (`set_the_pin_film_host_visible`).
    if pin_film_host::the_pins_chrome_is_owned() {
        unsafe { pin_film_host::set_the_pin_film_host_visible(false) };
    }

    // `VIDEO_HWND` alone is not the player: it can be stale (ffplay/mpv recreating its window;
    // `ffplay_window.rs::try_apply_noactivate_style` clears it) or 0 when never found, and a player
    // process can have more than one visible window. Hide every visible window of `VIDEO_PID` too, or
    // a collapse leaves a chrome-less film on screen.
    //
    // GOTCHA: skip a film the Shell draws through a thumbnail
    // (`the_pinned_player_was_begun_in_the_host`): its source is a top-level window of the player's
    // process, so `EnumWindows` + cross-thread `ShowWindow` would send a synchronous hide to the
    // player's thread; the host hidden above already hid the source with it (`pin_film_host` ->
    // `pin_film_thumbnail::set_the_source_visible`).
    let pid = VIDEO_PID.load(Ordering::SeqCst);
    let drawn_by_the_shell = pin_film_host::the_pinned_player_was_begun_in_the_host();
    if pid != 0 && !drawn_by_the_shell {
        let _ = EnumWindows(Some(hide_player_windows_callback), LPARAM(pid as isize));
    }

    if webview_preview::is_showing() {
        webview_preview::hide();
    }

    // Drop the page's DWM thumbnail registration after hiding its source: a standing registration
    // over an empty band is a black rectangle (same reason as `pin_swap::take_down_pinned_media`;
    // see `pin_page_thumbnail::forget_the_page_thumbnail_because`).
    pin_page_thumbnail::forget_the_page_thumbnail_because("the pin's siblings went down");
}

/// `EnumWindows` callback for `hide_pinned_siblings`: hide `hwnd` (`SW_HIDE`) when it belongs to
/// `pid` (`lparam`) and `IsWindowVisible`; returns `BOOL(1)` to continue enumeration.
unsafe extern "system" fn hide_player_windows_callback(
    hwnd: HWND,
    lparam: LPARAM,
) -> windows::Win32::Foundation::BOOL {
    let pid = lparam.0 as u32;
    let mut window_pid: u32 = 0;
    GetWindowThreadProcessId(hwnd, Some(&mut window_pid));
    if window_pid == pid && IsWindowVisible(hwnd).as_bool() {
        let _ = ShowWindow(hwnd, SW_HIDE);
    }
    windows::Win32::Foundation::BOOL(1)
}

/// Destroy the live bubble HWND and any retired one, and clear bubble state (menu, frame, ready
/// flag, drag, moved/carried latches); returns whether the live HWND was destroyed.
///
/// CONTRACT: `false` when no live bubble existed or `DestroyWindow` failed. Pairs `CreateWindowExW`
/// in `pin_bubble_window` with `DestroyWindow` so loop exit/teardown leaks no HWND.
/// XREF: test `src/ui/preview_window/pin_window/tests.rs::bubble_lifecycle_maintains_create_destroy_parity_through_pin_window`.
pub(super) fn destroy_pin_bubble() -> bool {
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = None;
    }
    if let Ok(mut frame) = BUBBLE_FRAME.lock() {
        *frame = None;
    }
    BUBBLE_FRAME_READY.store(false, Ordering::Release);
    PIN_BUBBLE_MOVED.store(false, Ordering::Release);
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);
    if let Ok(mut drag) = PIN_BUBBLE_DRAG.lock() {
        *drag = None;
    }
    let hwnd = PIN_BUBBLE_HWND.swap(0, Ordering::SeqCst);
    let retired = RETIRED_BUBBLE_HWND.swap(0, Ordering::SeqCst);
    if retired != 0 {
        forget_layered_surface(retired);
        if unsafe { IsWindow(HWND(retired as *mut _)) }.as_bool() {
            // Destroy the retired HWND too (kept only while hidden; normally 0, see
            // `RETIRED_BUBBLE_HWND`) so loop exit leaks no bubble window.
            let _ = unsafe {
                windows::Win32::UI::WindowsAndMessaging::DestroyWindow(HWND(retired as *mut _))
            };
        }
    }
    if hwnd == 0 {
        return false;
    }
    forget_layered_surface(hwnd);
    match unsafe { windows::Win32::UI::WindowsAndMessaging::DestroyWindow(HWND(hwnd as *mut _)) } {
        Ok(()) => true,
        Err(err) => {
            super::pin_trace::note_pin_trace!("pin bubble DestroyWindow failed {hwnd:#x}: {err:?}");
            false
        }
    }
}

/// Bubble teardown seam: hide then destroy through `PinWindow` (idempotent).
/// Test: `src/ui/preview_window/pin_window/tests.rs::bubble_lifecycle_maintains_create_destroy_parity_through_pin_window`.
#[allow(dead_code)]
pub(super) fn teardown_pin_bubble_on(window: &dyn PinWindow) {
    window.hide_pin_bubble();
    window.destroy_pin_bubble();
}

/// Collapse presentation seam: call `PinWindow::show_pin_bubble(anchor)` (production passes
/// `&Win32PinWindow` from `collapse_pin_to_at`; tests pass a recorder).
#[allow(dead_code)]
pub(super) fn present_pin_bubble_on(window: &dyn PinWindow, anchor: ScreenRegion) {
    window.show_pin_bubble(anchor);
}

/// Hide the bubble without destroying it (the HWND stays for reuse), if one exists.
pub(super) fn hide_pin_bubble() {
    // INVARIANT: a hidden bubble carries no menu; clear `BUBBLE_MENU` before hiding so the next
    // show starts without one.
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = None;
    }
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return;
    }

    unsafe {
        let _ = ShowWindow(HWND(hwnd as *mut _), SW_HIDE);
    }
}

/// Show (creating on first use) the round bubble centered on `anchor` — normally the minimize
/// button's own box (`pinned_minimize_box`), so a collapse always lands on the same square rather
/// than wherever the hand last dragged the bubble.
///
/// ORDER: clear `PIN_BUBBLE_CARRIED` and `BUBBLE_MENU`, place, paint (`render_pin_bubble`), then
/// show; a layered window shows its old surface between paints if shown before it is painted.
pub(super) unsafe fn show_pin_bubble(anchor: ScreenRegion) {
    // Fresh bubble is uncarried: `restore_pin` puts the pin back at its pre-collapse box unless
    // `PIN_BUBBLE_CARRIED` says the hand dragged the bubble.
    PIN_BUBBLE_CARRIED.store(false, Ordering::Release);

    // Menu never survives a show: clear whatever the previous bubble held.
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = None;
    }
    let (x, y, right, _) = bubble_box(anchor);
    let side = (right - x).max(1);

    let Some(hwnd) = pin_bubble_window() else {
        return;
    };

    if !IsWindowVisible(hwnd).as_bool() {
        let _ = MoveWindow(hwnd, x, y, side, side, false);
    }

    render_pin_bubble(hwnd);
    let _ = SetWindowPos(
        hwnd,
        HWND_TOPMOST,
        x,
        y,
        side,
        side,
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );
    let _ = ShowWindow(hwnd, SW_SHOWNOACTIVATE);
}

/// Box of a collapsed pin's round bubble: a `side x side` square centered on `anchor` (normally
/// the minimize button's box, `pinned_minimize_box`), `side = logical_px(dpi_at(anchor.0,
/// anchor.1), PIN_BUBBLE_PIXELS).max(16)`, clamped by `clamp_pinned_box` (allows past the
/// work-area top; keeps up to `PIN_KEEP_ON_SCREEN_PIXELS` on screen).
///
/// One function because `show_pin_bubble` places the bubble here and `collapse_pin_to_at` passes
/// the same box to `grab_bubble_frame`; `bubble_side`/`bubble_box_of` recompute the same side from
/// the window origin for streamed frames (`bubble_stream`) — keep the formulas in sync.
pub(super) fn bubble_box(anchor: ScreenRegion) -> ScreenRegion {
    let dpi = dpi_at(anchor.0, anchor.1);
    let side = logical_px(dpi, PIN_BUBBLE_PIXELS).max(16);

    let centre_x = (anchor.0 + anchor.2) / 2;
    let centre_y = (anchor.1 + anchor.3) / 2;
    let (x, y) = (centre_x - side / 2, centre_y - side / 2);
    let clamped = clamp_pinned_box((x, y, x + side, y + side), dpi, &DESKTOPS);
    (clamped.0, clamped.1, clamped.0 + side, clamped.1 + side)
}

/// Circle side in physical px for the display point `(box_.0, box_.1)`:
/// `logical_px(dpi_at(box_.0, box_.1), PIN_BUBBLE_PIXELS).max(16)`.
///
/// Shared by the collapse still (`grab_bubble_frame`) and streamed film frames (`bubble_stream`) so
/// the picture matches the circle; `render_pin_bubble`/`bubble_box`/`bubble_box_of` use the same
/// formula (the paint clamps it to the window with `.min(width).min(height).max(1)`) — keep in sync.
pub(super) fn bubble_side(box_: ScreenRegion) -> u32 {
    logical_px(dpi_at(box_.0, box_.1), PIN_BUBBLE_PIXELS).max(16) as u32
}

/// Box (screen px) the bubble window is standing in while it is up: `(left, top, left + side,
/// top + side)` from the window origin and DPI; `None` when the handle is 0, the window is hidden,
/// or it is iconic (minimized).
///
/// Read off the live window rather than remembered, so streamed film frames follow a dragged bubble
/// (`bubble_stream::settle` gets `bubble_box_on_screen()` each tick).
///
/// GOTCHA: returns the circle's square (side from `PIN_BUBBLE_PIXELS` at the window's DPI), never the
/// window's height — the window is taller while its menu is open (`open_bubble_menu`, clamped on
/// screen). A bubble not on screen has no box: a stream must not decode a film for a circle nobody
/// is looking at.
pub(super) fn bubble_box_on_screen() -> Option<ScreenRegion> {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return None;
    }

    let hwnd = HWND(hwnd as *mut _);
    if !unsafe { IsWindowVisible(hwnd).as_bool() } || unsafe { IsIconic(hwnd).as_bool() } {
        return None;
    }

    bubble_box_of(hwnd)
}

/// Circle square `(left, top, left + side, top + side)` for `hwnd`: origin from `window_origin`,
/// `side = logical_px(dpi_at(left, top), PIN_BUBBLE_PIXELS).max(16)` (same formula as `bubble_side`).
fn bubble_box_of(hwnd: HWND) -> Option<ScreenRegion> {
    let (x, y, ..) = window_origin(hwnd)?;
    let side = logical_px(dpi_at(x, y), PIN_BUBBLE_PIXELS).max(16);
    Some((x, y, x + side, y + side))
}

/// The bubble HWND while it is on screen as a bubble: nonzero handle and `IsWindowVisible`, else
/// `None`.
///
/// NOTE: does not check `IsIconic` (unlike `bubble_box_on_screen`): a Shell-minimized bubble is
/// still visible and returns `Some` (`bubble_is_minimized`). Used by
/// `pin_taskbar_mirror::mirror_source` (a bubble on screen is not a mirror source) and
/// `pin_taskbar::a_button_is_owed` (`showing_bubble_window().is_none()` means a taskbar stand-in is
/// owed). A hidden bubble or never-made handle is `None`.
pub(super) fn showing_bubble_window() -> Option<HWND> {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return None;
    }

    let hwnd = HWND(hwnd as *mut _);
    unsafe { IsWindowVisible(hwnd).as_bool().then_some(hwnd) }
}

/// Whether the collapsed pin's bubble is visible and iconic: the Shell minimized it (`Win`+`D` or
/// the taskbar button's minimize). While true `pin_taskbar::a_button_is_owed` returns true, so the
/// taskbar stand-in supplies the button (`keep_the_stand_in_up`).
pub(super) fn bubble_is_minimized() -> bool {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd == 0 {
        return false;
    }

    let hwnd = HWND(hwnd as *mut _);
    unsafe { IsWindowVisible(hwnd).as_bool() && IsIconic(hwnd).as_bool() }
}

/// Slot for a bubble HWND retired while hidden by `retire_the_bubble_window(true)`:
/// `pin_bubble_window` reuses it while `IsWindow`, and `destroy_pin_bubble` destroys it. No current
/// caller passes `true` (`pin_window.rs::end_pin` Watchdog arm passes `false`), so normally 0.
static RETIRED_BUBBLE_HWND: AtomicIsize = AtomicIsize::new(0);

/// Withdraw the published bubble handle (`PIN_BUBBLE_HWND` -> 0) when a pin has ended.
///
/// `hidden = true` stores a still-`IsWindow` handle in `RETIRED_BUBBLE_HWND` for reuse (caller
/// asserts the hide already ran synchronously). `hidden = false` (the one production call:
/// `pin_window.rs::end_pin` Watchdog arm) drops it, because the async `hide_this_bubble_window`
/// thread may still be in flight and a late hide on a reused HWND would hide the new bubble. Dead
/// handles / test stand-ins are forgotten.
pub(super) fn retire_the_bubble_window(hidden: bool) {
    let hwnd = PIN_BUBBLE_HWND.swap(0, Ordering::SeqCst);
    if hidden && hwnd != 0 && unsafe { IsWindow(HWND(hwnd as *mut _)) }.as_bool() {
        RETIRED_BUBBLE_HWND.store(hwnd, Ordering::SeqCst);
    }
}

/// Hide a bubble HWND captured before `PIN_BUBBLE_HWND` was withdrawn, for the watchdog end: called
/// on a spawned thread because the preview loop thread is not answering (`pin_window.rs::end_pin`
/// Watchdog arm). Clears `BUBBLE_MENU`, then `ShowWindow(..., SW_HIDE)` when `hwnd != 0`.
pub(super) fn hide_this_bubble_window(hwnd: isize) {
    if let Ok(mut menu) = BUBBLE_MENU.lock() {
        *menu = None;
    }
    if hwnd == 0 {
        return;
    }

    unsafe {
        let _ = ShowWindow(HWND(hwnd as *mut _), SW_HIDE);
    }
}

/// The bubble window, created lazily on the first `show_pin_bubble` and reused while it lives:
/// `WS_POPUP | WS_MINIMIZEBOX` with the preview window's ex-style (`WS_EX_LAYERED |
/// WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE`), so it stays out of the taskbar while up.
///
/// `WS_EX_NOACTIVATE` refuses focus until the first press clears it (`pin_set_focusable` in
/// `pin_bubble_proc`); `WS_MINIMIZEBOX` lets the Shell's Show Desktop minimize it, which makes
/// `bubble_is_minimized` true so `pin_taskbar`'s stand-in supplies the taskbar button.
/// `destroy_pin_bubble` destroys it at pin end/loop exit; the next collapse creates it again.
pub(super) unsafe fn pin_bubble_window() -> Option<HWND> {
    let mut existing = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if existing == 0 {
        let retired = RETIRED_BUBBLE_HWND.swap(0, Ordering::SeqCst);
        if retired != 0 && unsafe { IsWindow(HWND(retired as *mut _)) }.as_bool() {
            PIN_BUBBLE_HWND.store(retired, Ordering::SeqCst);
            existing = retired;
        }
    }
    if existing != 0 {
        let hwnd = HWND(existing as *mut _);
        // `DragAcceptFiles` is idempotent: arm drops on the reuse path too, so a window created
        // before the first arming is not a window the Shell refuses drops at
        // (`pin_drop::take_files_dropped_on`; `pin_bubble_proc` answers `WM_DROPFILES`).
        super::pin_drop::take_files_dropped_on(hwnd);
        return Some(hwnd);
    }

    let hinstance = GetModuleHandleW(None).ok()?;
    let hwnd = CreateWindowExW(
        WS_EX_LAYERED | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
        PIN_BUBBLE_CLASS,
        w!("Pinned preview"),
        WS_POPUP | WS_MINIMIZEBOX,
        0,
        0,
        1,
        1,
        None,
        None,
        hinstance,
        None,
    )
    .ok()?;

    PIN_BUBBLE_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
    // The bubble asks for drops (`DragAcceptFiles`; idempotent, runs on create and reuse paths,
    // and without it the Shell refuses drops with no cursor change and no `WM_DROPFILES`).
    // `pin_bubble_proc` answers `WM_DROPFILES` itself: the shared proc serves
    // `PREVIEW_CLASS`/`REAL_PIN_CLASS`, which are hidden while the pin is collapsed and the bubble
    // is what sits under the pointer (`pin_drop.rs` module contract).
    super::pin_drop::take_files_dropped_on(hwnd);
    Some(hwnd)
}

/// Paint the bubble window: compose the circle (media art, bars, mark via
/// `pin_chrome::paint_bubble`), the menu panel if open, and blit the buffer to the layered window
/// with `UpdateLayeredWindow`.
///
/// Sound bands come from `audio_meter::output_bands()` at paint time (nothing cached). `phase` is
/// wall-clock derived (`BUBBLE_PHASE_RADIANS_PER_SECOND`) and affects only the `Level` fallback
/// (`pin_chrome::peak_bars`), which keeps that wave moving while nothing else changes; `Bands` and
/// `Picture` ignore it.
pub(super) unsafe fn render_pin_bubble(hwnd: HWND) {
    let mut rect = RECT::default();
    if GetWindowRect(hwnd, &mut rect).is_err() {
        return;
    }

    let width = (rect.right - rect.left).max(1) as u32;
    let height = (rect.bottom - rect.top).max(1) as u32;
    let Some(bits) = ensure_layered_surface(hwnd.0 as isize, width, height) else {
        return;
    };
    let out = std::slice::from_raw_parts_mut(bits, width as usize * height as usize * 4);

    let Some(palette) = pin_chrome::ChromePalette::current() else {
        return;
    };

    // The circle keeps its own side (clamped to the window) at the window's top-left: the menu
    // below owns any extra height, so painting the whole window would centre the circle over the
    // menu instead of at the bubble's place.
    let side = (logical_px(dpi_at(rect.left, rect.top), PIN_BUBBLE_PIXELS).max(16) as u32)
        .min(width)
        .min(height)
        .max(1);

    let (art, mark) = bubble_art(side);
    let phase = SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|since| since.as_secs_f32() * BUBBLE_PHASE_RADIANS_PER_SECOND)
        .unwrap_or(0.0);

    // Bars source: `Bands` (7 live process-loopback bands, `audio_meter::output_bands`), `Level`
    // (fallback wave via `peak_bars`), `Picture` with a Play mark (playing film: loopback bands over
    // its own frame), else zeros. The guard is the mark, not the kind: `MediaType::bubble_mark`
    // gives Play only to playing Video/NativeVideo/Audio; a Picture mark is a page or a still.
    //
    // A film at `DEFAULT_VIDEO_VOLUME` (0) makes no sound (mpv gets `--aid=no` via
    // `video_launch::launched_without_audio`; ffplay is turned down at the mixer), so its bars are
    // zeros and its frame left as is — never force sound to animate the meter.
    let bars = match &art {
        BubbleArtOwned::Bands(bands) => *bands,
        BubbleArtOwned::Level(level) => pin_chrome::peak_bars(*level, phase),
        // Playing film over its own frame: app-loopback bands (zeros when silent).
        BubbleArtOwned::Picture(..) if mark == pin_chrome::BubbleMark::Play => {
            audio_meter::output_bands().unwrap_or([0.0; pin_chrome::BUBBLE_BARS])
        }
        _ => [0.0; pin_chrome::BUBBLE_BARS],
    };

    // Lend the owned art to `BubbleArt<'a>`: `Picture` keeps its buffer and ring; `Bands`/`Level`/
    // `None` become `BubbleArt::None` (their data travels via `bars` and `mark`; see `BubbleArtOwned`).
    let art = match &art {
        BubbleArtOwned::Picture(pixels, art_width, art_height, ring) => {
            pin_chrome::BubbleArt::Picture {
                pixels,
                width: *art_width,
                height: *art_height,
                ring: *ring,
            }
        }
        _ => pin_chrome::BubbleArt::None,
    };

    out.fill(0);

    // Paint the circle into its own `side x side` buffer, then copy rows into the top of the window:
    // `paint_bubble` fills whatever buffer it is handed, so the whole window would centre the
    // circle over the menu.
    let mut circle = vec![0u8; side as usize * side as usize * 4];
    pin_chrome::paint_bubble(&mut circle, side, side, &palette, art, bars, mark);
    for (row, chunk) in circle.chunks(side as usize * 4).enumerate() {
        let start = row * width as usize * 4;
        out[start..start + chunk.len()].copy_from_slice(chunk);
    }

    // Menu panel below the circle: theme panel, hovered row washed (`paint_menu_popup_at`), if open.
    if let Ok(menu) = BUBBLE_MENU.lock() {
        if let Some(menu) = menu.as_ref() {
            // GDI label text needs a `DibSurface`; use one sized to the panel (not the window), kept
            // across paints in `MENU_SURFACE` and zeroed before each use (`pin_menu_window` does the
            // same with `MENU_WINDOW_SURFACE`).
            let panel = menu.popup.panel;
            if panel.right > panel.left && panel.bottom > panel.top && !menu.rows.is_empty() {
                let wanted = (
                    (panel.right - panel.left).max(1) as u32,
                    (panel.bottom - panel.top).max(1) as u32,
                );
                MENU_SURFACE.with(|cell| {
                    let mut surface = cell.borrow_mut();
                    if surface
                        .as_ref()
                        .map(|surface| (surface.width, surface.height))
                        != Some(wanted)
                    {
                        *surface = DibSurface::create(wanted.0, wanted.1);
                    }
                    let Some(surface) = surface.as_ref() else {
                        return;
                    };

                    let blanked = unsafe {
                        std::slice::from_raw_parts_mut(
                            surface.bits(),
                            surface.width as usize * surface.height as usize * 4,
                        )
                    };
                    blanked.fill(0);

                    pin_chrome::paint_menu_popup_at(
                        out,
                        width as i32,
                        &palette,
                        &menu.popup,
                        &menu.rows,
                        menu.hover,
                        surface,
                        menu.dpi as f32 / 96.0,
                        (panel.left, panel.top),
                    );
                });
            }
        }
    }

    let dst_point = POINT {
        x: rect.left,
        y: rect.top,
    };
    let size = SIZE {
        cx: width as i32,
        cy: height as i32,
    };
    let src_point = POINT { x: 0, y: 0 };
    let blend = BLENDFUNCTION {
        BlendOp: AC_SRC_OVER as u8,
        BlendFlags: 0,
        SourceConstantAlpha: 255,
        AlphaFormat: AC_SRC_ALPHA as u8,
    };

    if let Some(mem_dc) = layered_surface_dc(hwnd.0 as isize) {
        let _ = UpdateLayeredWindow(
            hwnd,
            None,
            Some(&dst_point),
            Some(&size),
            mem_dc,
            Some(&src_point),
            COLORREF(0),
            Some(&blend),
            ULW_ALPHA,
        );
    }
}

/// Repaint the bubble window if its HWND exists.
///
/// CONTRACT: no-op only while `PIN_BUBBLE_HWND == 0`; the HWND persists while hidden, so the
/// caller's `pin_is_collapsed()` gate (`src/ui/preview_window/event_loop.rs::run_preview_window`) is what keeps this from
/// painting while the pin's own window is up. Triggered when bubble play state or pinned path
/// changes, `BUBBLE_FRAME_READY` is set, or `BUBBLE_REPAINT` (33 ms) elapses while
/// `playing && bubble_bars_are_moving()`.
pub(super) unsafe fn repaint_pin_bubble() {
    let hwnd = PIN_BUBBLE_HWND.load(Ordering::SeqCst);
    if hwnd != 0 {
        render_pin_bubble(HWND(hwnd as *mut _));
    }
}

/// Owned bubble art: owning counterpart of `pin_chrome::BubbleArt<'a>` (which borrows during one
/// paint). `bubble_art` builds it from a frame/thumbnail/bands; `render_pin_bubble` lends it into
/// `BubbleArt` for `paint_bubble`.
pub(super) enum BubbleArtOwned {
    /// `(pixels, width, height, ring)`: straight-alpha BGRA pixels (all current callers pass
    /// `side x side`), plus optional ring colour override. `ring = Some(rgb)` for streamed film
    /// frames (the still's `average_color` when `Some`, so the ring stays one colour while frames
    /// play); `None` -> `paint_bubble` derives the ring from the picture's own `average_color`
    /// (fallback `palette.accent`).
    Picture(Vec<u8>, u32, u32, Option<[u8; 3]>),
    /// Seven bands of this app's own playback (process loopback), 0.0..=1.0 each, low to high
    /// (`audio_meter::output_bands`, `pin_chrome::BUBBLE_BARS`).
    Bands([f32; pin_chrome::BUBBLE_BARS]),
    /// Fallback meter level 0.0..=1.0 when `audio_meter::output_bands()` returns `None` (no
    /// process loopback): `audio_meter::output_peak()` (default output endpoint mix peak, all
    /// machine audio), `None` -> 0.0; drawn as `pin_chrome::peak_bars(level, phase)`.
    Level(f32),
    /// No art: bare face and mark only.
    None,
}

/// Art and `BubbleMark` for the bubble paint (see `pin_chrome::paint_bubble`).
///
/// Arms: `Video` (external player) -> newest `bubble_stream` frame if one has landed, else
/// `BUBBLE_FRAME` (collapse still, or the paused frame handed over by `keep_bubble_frame`);
/// `NativeVideo` -> `bubble_thumbnail` of the engine frame held in `CURRENT_MEDIA`; `Pdf` ->
/// `BUBBLE_FRAME` (page one, grabbed by `grab_the_pages_first`); `Audio` while playing ->
/// `audio_meter::output_bands()` or `Level(output_peak)` fallback; other `has_bubble_picture()`
/// kinds -> `bubble_thumbnail`; else `None`. Marks come from `MediaType::bubble_mark(playing)`:
/// Play/Pause for Video/NativeVideo/Audio, Page for Text/Archive/Peazip, Picture otherwise; a paused
/// sound gets `None` art and the Pause glyph (a histogram is a picture of sound being made).
///
/// ORDER: `bubble_is_playing()` is asked before `CURRENT_MEDIA.lock()` and must never be called
/// while holding it: `pin_is_playing` (via `current_media_type`) and `a_sound_is_playing` both lock
/// `CURRENT_MEDIA`, and a non-reentrant mutex locked twice on one thread hangs. Everything below
/// runs with the media guard held, so playback must not be asked again further down.
pub(super) fn bubble_art(side: u32) -> (BubbleArtOwned, pin_chrome::BubbleMark) {
    let playing = bubble_is_playing();

    let Ok(media) = CURRENT_MEDIA.lock() else {
        return (BubbleArtOwned::None, pin_chrome::BubbleMark::Picture);
    };
    let Some(media) = media.as_ref() else {
        return (BubbleArtOwned::None, pin_chrome::BubbleMark::Picture);
    };

    let mark = media.media_type.bubble_mark(playing);
    let art = match media.media_type {
        MediaType::Video => {
            let frame = BUBBLE_FRAME.lock().ok().and_then(|frame| frame.clone());

            // The bubble paints an external player's film itself, from `bubble_stream` frames read
            // beside the player: the player's window is hidden with the pin and never moved into the
            // circle (its region, topmost band and resizes would fight the bubble). `frame` is the
            // still used both for the ring colour and as fallback when no stream frame exists.
            if let Some((pixels, side)) = bubble_stream::latest_frame() {
                // Ring colour is the still's, not the passing frame's: averaging each frame makes
                // the ring flicker; it is the file's colour, not a reading of the current frame.
                let ring = frame.and_then(|frame| pin_chrome::average_color(&frame.pixels));
                BubbleArtOwned::Picture(pixels, side, side, ring)
            } else {
                frame
                    .map(|frame| {
                        BubbleArtOwned::Picture(frame.pixels, frame.side, frame.side, None)
                    })
                    .unwrap_or(BubbleArtOwned::None)
            }
        }
        MediaType::NativeVideo => bubble_thumbnail(media, side)
            .map(|pixels| BubbleArtOwned::Picture(pixels, side, side, None))
            .unwrap_or(BubbleArtOwned::None),
        // `Pdf` always uses `BUBBLE_FRAME`, never `media.current_pixels()`: in Full Mode the media
        // is `a_documents_media`'s 1x1 placeholder (Chromium's viewer hides the band), so page one
        // is rendered from the file at collapse (`grab_bubble_frame` -> `grab_the_pages_first`, on a
        // thread of its own) and lands in `BUBBLE_FRAME`; none -> `None`.
        MediaType::Pdf => {
            let frame = BUBBLE_FRAME.lock().ok().and_then(|frame| frame.clone());

            frame
                .map(|frame| BubbleArtOwned::Picture(frame.pixels, frame.side, frame.side, None))
                .unwrap_or(BubbleArtOwned::None)
        }
        // Audio only while playing: live loopback bands when `output_bands` succeeds, else the
        // mixer-peak `Level` fallback; not playing -> `None` + Pause mark.
        MediaType::Audio if playing => match audio_meter::output_bands() {
            Some(bands) => BubbleArtOwned::Bands(bands),
            None => BubbleArtOwned::Level(audio_meter::output_peak().unwrap_or(0.0)),
        },
        kind if kind.has_bubble_picture() => bubble_thumbnail(media, side)
            .map(|pixels| BubbleArtOwned::Picture(pixels, side, side, None))
            .unwrap_or(BubbleArtOwned::None),
        _ => BubbleArtOwned::None,
    };

    (art, mark)
}

/// Whether the media the pin stands for is playing now, using the `PinnedPreview` in hand (no pin
/// state lookup); `false` when no media kind is current or has no play state.
///
/// `Video`/`NativeVideo`: `pin_is_playing(&pin.transport)` — the same read the bar paints from
/// (`paint.rs`). `Audio`: `a_sound_is_playing()` — ffplay route is
/// `CURRENT_MEDIA.video_process.is_some()` (a killed held player's pid is not trusted), engine
/// route is `video_player::is_playing() && !video_player::is_paused()` (a held engine session still
/// answers `is_playing`, so the pause flag must be excluded). No player -> false.
///
/// ORDER: asked before `CURRENT_MEDIA` is taken and never under it — `current_media_type` and
/// `a_sound_is_playing` lock `CURRENT_MEDIA` (see `bubble_art`; locking a non-reentrant mutex twice
/// on one thread hangs). Takes `&PinnedPreview` instead of calling `pin_state()` because menu
/// readers already hold the pin lock (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint` calls this); re-locking
/// `PIN_STATE` would hang.
pub(super) fn pin_media_is_playing(pin: &PinnedPreview) -> bool {
    match current_media_type() {
        Some(MediaType::Video) | Some(MediaType::NativeVideo) => pin_is_playing(&pin.transport),
        Some(MediaType::Audio) => a_sound_is_playing(),
        _ => false,
    }
}

/// `pin_media_is_playing` for a caller with no pin in hand: holds the `pin_state()` guard across
/// the call (pin lock -> media lock order) and returns `false` when there is no pin or no media.
pub(super) fn bubble_is_playing() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(pin_media_is_playing))
        .unwrap_or(false)
}

/// Whether a bubble's bars animate (the preview loop only repaints it on a clock for these):
/// `Audio` -> true; `Video`/`NativeVideo` -> `pinned_volume_level() > 0`; else false.
///
/// A sound's bands move every ~33 ms while it plays. A film's bars are the same process-loopback
/// bands over its frame and move only while it makes sound: at level 0 the film is silent on every
/// route (mpv gets `--aid=no` via `video_launch::launched_without_audio`; ffplay and the media
/// engine are set to volume 0), so `audio_meter::output_bands` is silent and nothing repaints.
///
/// Playback is not asked here: the caller computes `playing && bubble_bars_are_moving()` (play state
/// has its own repaint trigger), so a held film is not claimed to be making sound (see the bubble
/// repaint in `src/ui/preview_window/event_loop.rs::run_preview_window` and `BUBBLE_REPAINT`).
pub(super) fn bubble_bars_are_moving() -> bool {
    match current_media_type() {
        Some(MediaType::Audio) => true,
        Some(MediaType::Video) | Some(MediaType::NativeVideo) => pinned_volume_level() > 0,
        _ => false,
    }
}

/// Square `side` BGRA thumbnail of the frame held in `media`: cover-scaled and centre-cropped from
/// `media.current_pixels()` (in-memory frame, never decoded from file again); `None` when the frame
/// is missing/short or `side == 0`.
pub(super) fn bubble_thumbnail(media: &MediaData, side: u32) -> Option<Vec<u8>> {
    let (width, height) = (media.current_width(), media.current_height());
    if width == 0 || height == 0 || side == 0 {
        return None;
    }

    let frame = media.current_pixels();
    let expected = width as usize * height as usize * 4;
    if frame.len() < expected {
        return None;
    }

    // Frames are straight-alpha BGRA; the image crate works in RGBA -> swap R and B on the way in
    // and on the way out.
    let rgba: Vec<u8> = frame[..expected]
        .as_chunks::<4>()
        .0
        .iter()
        .flat_map(|pixel| [pixel[2], pixel[1], pixel[0], pixel[3]])
        .collect();
    let picture = image::RgbaImage::from_raw(width, height, rgba)?;

    // Cover-scale (not fit) and crop the centre: the bubble shows the middle of the picture at its
    // own size.
    let scale = (side as f32 / width as f32).max(side as f32 / height as f32);
    let scaled_width = ((width as f32 * scale).round() as u32).max(side);
    let scaled_height = ((height as f32 * scale).round() as u32).max(side);
    let scaled = resize_rgba_image(&picture, scaled_width, scaled_height);
    let cropped = image::imageops::crop_imm(
        &scaled,
        (scaled_width - side) / 2,
        (scaled_height - side) / 2,
        side,
        side,
    )
    .to_image();

    let mut out = Vec::with_capacity(side as usize * side as usize * 4);
    for pixel in cropped.pixels() {
        out.extend_from_slice(&[pixel[2], pixel[1], pixel[0], pixel[3]]);
    }

    Some(out)
}

/// Bubble window procedure. Left click on an unfocused bubble only focuses it; an unmoved left click
/// on an already-focused bubble restores the pin (`bubble_click_restores`). Drag carries the bubble
/// (`carry_bubble_drag`); Space runs `bubble_space_command`; right click opens `open_bubble_menu`;
/// Escape closes an open menu; a file dropped on the bubble goes through `pin_drop::take_drop` into
/// `pin_drop::PIN_DROP` (`put_away = pin_is_collapsed()`, true for the bubble) and wakes the preview
/// loop; WM_PAINT repaints; `WM_CHAR` is swallowed.
pub(super) unsafe extern "system" fn pin_bubble_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_LBUTTONDOWN => {
            // ORDER: with the menu up the press belongs to the menu first (row press or dismiss,
            // `bubble_menu_press`) and returns — no drag, no focus, no restore for it.
            if bubble_menu_is_open() {
                if let (Some(cursor), Some(origin)) = (
                    cursor_screen_point(),
                    window_origin(hwnd).map(|rect| (rect.0, rect.1)),
                ) {
                    bubble_menu_press(hwnd, cursor.0 - origin.0, cursor.1 - origin.1);
                }
                return LRESULT(0);
            }
            // Remember whether the bubble already had the keyboard: the first click only focuses
            // (the bubble stays up for Space); a click on an already-focused bubble restores
            // (`bubble_click_restores` reads this via `BUBBLE_PRESS_FOCUSED`).
            let was_focused = bubble_is_focused();
            BUBBLE_PRESS_FOCUSED.store(was_focused, Ordering::Release);
            if !was_focused {
                // One-way: clears `WS_EX_NOACTIVATE` via `pin_set_focusable` and never restores it
                // for this HWND (the window persists hidden across bubbles; destroyed window gets a
                // fresh style). Mirrors the pin's focus take (`pin_take_focus`).
                pin_set_focusable(hwnd, true);
                let _ = SetForegroundWindow(hwnd);
                let _ = SetFocus(hwnd);
            }

            let cursor = cursor_screen_point();
            let origin = window_origin(hwnd).map(|rect| (rect.0, rect.1));

            // Capture the drag origin once for the whole drag: `(grab offset from window origin,
            // press screen point)`. Offset places the bubble in `drag_pin_bubble`; press point is the
            // slop/click baseline.
            if let (Ok(mut drag), Some(cursor), Some(origin)) =
                (PIN_BUBBLE_DRAG.lock(), cursor, origin)
            {
                *drag = Some(((cursor.0 - origin.0, cursor.1 - origin.1), cursor));
            }
            PIN_BUBBLE_MOVED.store(false, Ordering::Release);
            let _ = SetCapture(hwnd);

            // A film's window is hidden with the pin at collapse; the bubble (not the film) is what
            // moves, and `bubble_stream` follows the circle's box (`bubble_box_on_screen`) as
            // `drag_pin_bubble` moves the window.

            // Carry the drag here, not on the loop's next tick: the pointer holds the bubble and it
            // does not wait for a tick (`carry_bubble_drag`).
            carry_bubble_drag(hwnd);
            LRESULT(0)
        }
        WM_MOUSEMOVE => {
            // Menu open: wash follows the pointer (`bubble_menu_hover`); no drag starts under a menu.
            if bubble_menu_is_open() {
                bubble_menu_hover(hwnd);
                LRESULT(0)
            } else {
                // Read the pointer fresh from the cursor, not message coordinates (they are in the
                // window this drag moves; see `drag_pin_bubble`).
                drag_pin_bubble(hwnd);
                LRESULT(0)
            }
        }
        WM_LBUTTONUP => {
            // Menu up: this release ends no drag — the press belonged to the menu, whose capture
            // stays until `close_bubble_menu`; clear the drag slot only.
            if bubble_menu_is_open() {
                drop_bubble_drag();
                return LRESULT(0);
            }
            let dragging = PIN_BUBBLE_DRAG
                .lock()
                .map(|mut drag| drag.take().is_some())
                .unwrap_or(false);

            if dragging {
                let _ = ReleaseCapture();
                let was_focused = BUBBLE_PRESS_FOCUSED.swap(false, Ordering::AcqRel);
                if bubble_click_restores(was_focused, PIN_BUBBLE_MOVED.load(Ordering::Acquire)) {
                    // Unmoved click on an already-focused bubble restores it (`bubble_click_restores`);
                    // the focusing click stays a bubble so Space has a window to hold.
                    ask_pin(PinCommand::Restore);
                }
            }
            LRESULT(0)
        }
        WM_DROPFILES => {
            // Drop on the collapsed bubble: the pin's own window is hidden while collapsed, so the
            // bubble is what the Shell drops on (`pin_bubble_window` armed `DragAcceptFiles`). Same
            // road as `window_proc.rs` `WM_DROPFILES`: `pin_drop::take_drop` consumes the `HDROP`
            // (calls `DragFinish` on every road) and keeps only a showable path; the drop is stored
            // in `pin_drop::PIN_DROP` with the collapsed state and the loop is woken. Its next
            // tick restores the pin (`restore_pin(..., PinRestore::Update)` when `put_away`) and
            // installs the file by the ordinary pick road
            // (`src/ui/preview_window/event_loop.rs::run_preview_window`). Nothing reaches
            // `DefWindowProcW` (the `HDROP` is already released).
            let path = super::pin_drop::take_drop(HDROP(wparam.0 as _));
            if let Some(path) = path {
                if let Ok(mut slot) = super::pin_drop::PIN_DROP.lock() {
                    *slot = Some(super::pin_drop::DroppedOn {
                        path,
                        put_away: pin_is_collapsed(),
                    });
                }
                crate::app::seam::wake_preview_loop();
            }
            LRESULT(0)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_CAPTURECHANGED => {
            // Capture loss ends the drag where it stands: no capture = not carried
            // (`carry_bubble_drag` exits on `GetCapture() != hwnd` or `!bubble_is_being_dragged()`).
            // Drop the drag slot and close any menu that held the pointer, or it outlives the hand.
            drop_bubble_drag();
            close_bubble_menu(hwnd);
            LRESULT(0)
        }
        WM_RBUTTONUP => {
            // Right click opens the bubble's themed menu (`open_bubble_menu`); row presses become
            // `PinCommand`s answered by the loop (`bubble_menu_press` -> `shared_menu_row_press`).
            open_bubble_menu(hwnd);
            LRESULT(0)
        }
        WM_KEYDOWN | WM_SYSKEYDOWN => {
            // Space (non-repeat: `KEY_REPEAT`): `bubble_space_command` asks TogglePlayback for a
            // film/sound unless `Prioritize Shortcuts` is on, else PinKey (collapsed pin -> restore;
            // `pin_geometry.rs::pin_command_request`). Mirrors the pin window's Space
            // (`toggle_pinned_by_key`). Escape closes the menu when open; else DefWindowProcW.
            if wparam.0 as i32 == VK_ESCAPE.0 as i32 && bubble_menu_is_open() {
                close_bubble_menu(hwnd);
                LRESULT(0)
            } else if wparam.0 as i32 == VK_SPACE.0 as i32 {
                if lparam.0 & KEY_REPEAT == 0 {
                    ask_pin(bubble_space_command(
                        current_media_type(),
                        pin_shortcuts_prioritize(),
                    ));
                }
                LRESULT(0)
            } else {
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
        }
        WM_CHAR => {
            // Swallow every WM_CHAR: keys were already answered at WM_KEYDOWN; DefWindowProcW would
            // beep for a key the bubble handles (same rule as `window_proc.rs` WM_CHAR).
            LRESULT(0)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let _ = BeginPaint(hwnd, &mut ps);
            render_pin_bubble(hwnd);
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

/// Carry the bubble with the pointer: place the window at cursor minus the press-time grab offset,
/// clamped by `clamp_pinned_box` (cursor display DPI, `DESKTOPS`).
///
/// WHY cursor placement, not a delta from mouse-message coordinates: those coordinates are relative
/// to the window being moved, so a delta may already include or miss this app's `SetWindowPos` and
/// the window ends up correcting its own motion (stutter/overshoot). Reading the cursor fresh each
/// message and using only cursor, grab offset and window size (`window_origin`) — never the
/// window's own position — makes late, duplicate or missing messages harmless.
///
/// `grab` (pointer offset from the window origin, captured at the press in `pin_bubble_proc`) keeps
/// the bubble from jumping its middle under the pointer on first move. Moving past the slop
/// (`logical_px(96, PIN_DRAG_SLOP_PIXELS).max(2)` = 4 px, Manhattan distance, not display-DPI
/// scaled) sets `PIN_BUBBLE_MOVED` and `PIN_BUBBLE_CARRIED`; before that nothing is placed, so a
/// shivering click stays a click.
pub(super) unsafe fn drag_pin_bubble(hwnd: HWND) {
    let Ok(drag) = PIN_BUBBLE_DRAG.lock() else {
        return;
    };
    let Some((grab, press)) = *drag else {
        return;
    };
    drop(drag);

    let Some((x, y)) = cursor_screen_point() else {
        return;
    };

    let slop = (logical_px(96, PIN_DRAG_SLOP_PIXELS)).max(2);
    if (x - press.0).abs() + (y - press.1).abs() > slop {
        PIN_BUBBLE_MOVED.store(true, Ordering::Release);
        PIN_BUBBLE_CARRIED.store(true, Ordering::Release);
    }
    if !PIN_BUBBLE_MOVED.load(Ordering::Acquire) {
        return;
    }

    let Some((_, _, width, height)) = window_origin(hwnd) else {
        return;
    };
    let dpi = dpi_at(x, y);
    let target = clamp_pinned_box(
        (
            x - grab.0,
            y - grab.1,
            x - grab.0 + width,
            y - grab.1 + height,
        ),
        dpi,
        &DESKTOPS,
    );

    let _ = SetWindowPos(
        hwnd,
        HWND_TOPMOST,
        target.0,
        target.1,
        0,
        0,
        SWP_NOSIZE | SWP_NOACTIVATE,
    );
}

/// Whether `PIN_BUBBLE_DRAG` currently holds a drag (poisoned lock -> false). Read by
/// `carry_bubble_drag`'s loop condition; the release handler takes the same slot directly
/// (`PIN_BUBBLE_DRAG.lock().map(|mut drag| drag.take())`).
pub(super) fn bubble_is_being_dragged() -> bool {
    PIN_BUBBLE_DRAG
        .lock()
        .map(|drag| drag.is_some())
        .unwrap_or(false)
}

/// Clear the drag slot (`PIN_BUBBLE_DRAG = None`); capture is not touched here. Called from
/// `WM_CAPTURECHANGED` and the menu-open `WM_LBUTTONUP` branch (menu capture is released in
/// `close_bubble_menu`).
pub(super) fn drop_bubble_drag() {
    if let Ok(mut drag) = PIN_BUBBLE_DRAG.lock() {
        *drag = None;
    }
}

/// Carry the bubble while the pointer button holds it: pump and dispatch window messages, wait on
/// the next pointer message, and end when the drag ends.
///
/// WHY not leave it to the preview loop: that wait is `FRAME_WAIT_MS` (16 ms) with something on
/// screen and `IDLE_WAIT_MS`/`STATIC_PIN_IDLE_WAIT_MS` (1500 ms) with nothing — every wait is pointer
/// movement the bubble missed, and a small window under the cursor is read against the pointer
/// itself. So the thread waits on its own message queue (`MsgWaitForMultipleObjectsEx` with
/// `QS_ALLINPUT | MWMO_INPUTAVAILABLE`, timeout `PIN_BUBBLE_DRAG_WAIT_MS` 100 ms) and each move is
/// applied where it lands (`drag_pin_bubble`) rather than batched a tick later.
///
/// `note_preview_alive()` every pass keeps `preview_stall_ms()` fresh so the Explorer hook's stall
/// sweep (`src/shell/explorer_hook/main_loop.rs`) does not treat a long drag as a dead preview loop.
///
/// Exits on: `Carry::is_exhausted` (`PIN_BUBBLE_DRAG_CARRY_MS` 2000 ms), `pump_window_messages()`
/// false, `!RUNNING`, `!bubble_is_being_dragged()` (release took the slot, or capture lost via
/// `WM_CAPTURECHANGED`), or `GetCapture() != hwnd`. The `MsgWait` timeout bounds the one case no
/// message arrives for (state cleared elsewhere).
pub(super) unsafe fn carry_bubble_drag(hwnd: HWND) {
    // Same 2000 ms bound as `carry_pin_drag_with_the_hand` (`PIN_DRAG_WAIT_MS`): `Carry::begin` sets
    // the deadline; `Carry::pump_window_messages` drains the window queue through the free
    // `pump_window_messages` (`tick.rs`). See `Carry` in `src/ui/preview_window/pin_drag.rs`.
    let mut carry = Carry::begin(PIN_BUBBLE_DRAG_CARRY_MS);

    loop {
        if carry.is_exhausted() {
            return;
        }
        note_preview_alive();

        // Drain everything queued to the bubble's wndproc: a move carries the bubble
        // (`drag_pin_bubble`), release/capture-lost ends the drag in its handler.
        if !carry.pump_window_messages() {
            return;
        }

        if !RUNNING.load(Ordering::SeqCst) || !bubble_is_being_dragged() || GetCapture() != hwnd {
            return;
        }

        // Queue empty: wait for the pointer's next message (not the loop's tick); the wait ends on
        // input so the bubble moves with the hand, and its 100 ms timeout re-checks exit conditions.
        let _ = MsgWaitForMultipleObjectsEx(
            None,
            PIN_BUBBLE_DRAG_WAIT_MS,
            QS_ALLINPUT,
            MWMO_INPUTAVAILABLE,
        );
    }
}

/// `(left, top, width, height)` of `hwnd` in screen physical px via `GetWindowRect` (includes the
/// non-client frame); `None` when the call fails.
pub(super) fn window_origin(hwnd: HWND) -> Option<(i32, i32, i32, i32)> {
    let mut rect = RECT::default();
    unsafe {
        GetWindowRect(hwnd, &mut rect).ok()?;
    }

    Some((
        rect.left,
        rect.top,
        rect.right - rect.left,
        rect.bottom - rect.top,
    ))
}

/// Slot a window-procedure-side resize/drag writes a new pin content box into for the preview
/// loop: screen px, drained once per tick into `PreviewMessage::PinBox`
/// (`src/ui/preview_window/event_loop.rs::run_preview_window`, only when `pin_request.is_none()`), and cleared at pin end
/// (`pin_lifecycle.rs::end_pin_beside_the_state`) and swap take-up
/// (`pin_playback.rs::reconcile_swap_take_up` -> `drain_pin_box_request`).
///
/// WHY: the window procedure owns the pointer during a drag and must keep the window moving; the
/// loop owns the media layout. The slot lets the loop lay media out at the box the drag settled on
/// — the same `PinBox` work a maximize/reset/zoom pushes (`src/ui/preview_window/pin_geometry.rs`).
/// Producer: `pin_drag.rs::finish_pin_drag` (resize, or text page screen-height change).
pub(super) static PIN_BOX_REQUEST: Lazy<Mutex<Option<ScreenRegion>>> =
    Lazy::new(|| Mutex::new(None));
