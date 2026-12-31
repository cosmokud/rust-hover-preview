//! Window procedure shared by the hover preview window
//! (`src/ui/preview_window/event_loop.rs::PREVIEW_CLASS`) and the real pin window
//! (`pin_real_window::REAL_PIN_CLASS`), plus the key mapping, media-point and close-ask helpers it
//! calls before anything reaches the preview loop.

use super::pin_trace::note_pin_trace;
use super::*;

/// Drops the current hover preview and hides `hwnd` so the next replay/hover starts fresh after a
/// display change or power transition: clears hover chrome and pointer holds, cancels/stops the
/// media in `CURRENT_MEDIA`, and hides the engine page window (`webview_preview::hide` keeps the
/// engine warm). Callers: `WM_DISPLAYCHANGE`/`WM_DPICHANGED` while not pinned, and both
/// `WM_POWERBROADCAST` branches.
pub(super) unsafe fn reset_preview_after_display_change(hwnd: HWND) {
    hover_chrome::clear();
    let _ = ShowWindow(hwnd, SW_HIDE);
    clear_pointer_hold();

    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(ref mut media) = *current {
            media.cancel_background_work();
            stop_video_playback(media);
        }
        *current = None;
    }

    // The engine page is a top-level window of its own, like a player window: take it down so it is
    // not left at the old display placement; the replay places it again.
    webview_preview::hide();
}

/// `lParam` bit 30 of `WM_KEYDOWN`/`WM_SYSKEYDOWN`: set on every auto-repeat, clear on the first
/// press. Read by `window_proc` (repeat-suppressed keys) and by
/// `src/ui/preview_window/pin_bubble.rs` (`Space` in the bubble proc).
pub(super) const KEY_REPEAT: isize = 1 << 30;

/// Maps one key-down on the focused pin window to the `PinCommand` it asks for.
///
/// CONTRACT: not a hook table — only keys Windows routed to this focused window reach it (a pin
/// that was never clicked is not focused and is sent no keys). `window_proc` calls it through
/// `pinned_key_message_command` for `WM_KEYDOWN` only. The keyboard hook mirrors the same keys for
/// when the caret is in the pin's player window (`crate::app::seam::PIN_KEY_COMMANDS` decoded by
/// `hook_pin_key_command`); both tables must stay in step.
///
/// `Space` maps to `TogglePlayback`; `window_proc` turns that into `PinKey` when `Space` is the pin
/// key (`pin_key_presses`). The loop gives `PinKey` its meaning (`PinCommand::PinKey`): collapsed
/// -> restore; else close, unless the media is video/audio and `Prioritize Shortcuts` is off, in
/// which case the Space shortcut toggles playback (`pin_toggle_target`,
/// `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
pub(super) fn pinned_key_command(vk: i32) -> Option<PinCommand> {
    // `VK_*` are constants, not patterns, so comparisons are guards rather than match arms.
    // `VK_LEFT`/`VK_RIGHT` -> `Previous`/`Next`: a focused text page's caret consumes them first
    // (`text_caret::command_move` in `pin_command_request`).
    if vk == VK_LEFT.0 as i32 {
        return Some(PinCommand::Previous);
    }

    if vk == VK_RIGHT.0 as i32 {
        return Some(PinCommand::Next);
    }

    // `VK_UP`/`VK_DOWN` -> `CaretUp`/`CaretDown` and `VK_PRIOR`/`VK_NEXT` -> `PageBack`/`PageOn` are
    // distinct commands so the loop can give a focused text page a line vs a screenful
    // (`PinCommand::CaretUp`, `PinCommand::PageBack`), else step the playlist pick or the folder
    // walk (`pin_command_request`).
    if vk == VK_UP.0 as i32 {
        return Some(PinCommand::CaretUp);
    }

    if vk == VK_PRIOR.0 as i32 {
        return Some(PinCommand::PageBack);
    }

    if vk == VK_DOWN.0 as i32 {
        return Some(PinCommand::CaretDown);
    }

    if vk == VK_NEXT.0 as i32 {
        return Some(PinCommand::PageOn);
    }

    // `VK_HOME`/`VK_END` -> `PageTop`/`PageBottom`: page line end (document end under Ctrl) when a
    // text caret has focus, else playlist first/last row, else folder-walk jump
    // (`pin_command_request`, `text_caret::page_has_focus`).
    if vk == VK_HOME.0 as i32 {
        return Some(PinCommand::PageTop);
    }

    if vk == VK_END.0 as i32 {
        return Some(PinCommand::PageBottom);
    }

    // `VK_F3` -> `FindNext`: steps an open find bar or finds the next match of the page selection
    // (`PinCommand::FindNext`).
    if vk == VK_F3.0 as i32 {
        return Some(PinCommand::FindNext);
    }

    if vk == VK_ESCAPE.0 as i32 {
        return Some(PinCommand::Close);
    }

    if vk == VK_SPACE.0 as i32 {
        return Some(PinCommand::TogglePlayback);
    }

    // `VK_RETURN` -> `PlayRow` in every pin kind: the loop plays the playlist band's picked row if
    // the band is up with a pick, else falls through to the plain-Return open key when configured
    // (`PinCommand::PlayRow`).
    if vk == VK_RETURN.0 as i32 {
        return Some(PinCommand::PlayRow);
    }

    // `VK_T` -> `NextSubtitle`: mpv cycles subtitle tracks over IPC
    // (`mpv_ipc::cycle_subtitles`); the FFmpeg route writes `PinTransport::subtitle` then relaunches
    // (`pin_playback::step_pinned_subtitle`, `PinCommand::NextSubtitle`). Repeats are let through
    // by `pinned_key_down_command` (unlike Space/Return): one press (or repeat) asks for one track.
    if vk == b'T' as i32 {
        return Some(PinCommand::NextSubtitle);
    }

    None
}

/// Decodes a hook-counted pin-key command index (`crate::app::seam::PIN_KEY_COMMANDS`, plus
/// `crate::app::seam::PIN_COMMAND_PIN_KEY` = 13) into the `PinCommand`.
///
/// CONTRACT: must stay in step with `src/shell/key_input.rs::key_hook_proc` and
/// `crate::app::seam::PIN_KEY_COMMANDS` (guarded by
/// `src/ui/preview_window/tests/pin_input.rs::the_hook_and_the_pin_window_answer_the_same_keys_the_same_way`);
/// an index nothing here names is a key swallowed for nothing. WHY numbers over there: the
/// `WH_KEYBOARD_LL` callback may not take the pin lock, so it counts into atomics.
pub(super) fn hook_pin_key_command(command: u8) -> Option<PinCommand> {
    match command {
        0 => Some(PinCommand::Previous),
        1 => Some(PinCommand::Next),
        2 => Some(PinCommand::Close),
        3 => Some(PinCommand::TogglePlayback),
        // 13 = `PIN_COMMAND_PIN_KEY`: `Space` also matched the pin-key chord, so the loop answers
        // it as the pin key's own press rather than play/pause (`PinCommand::PinKey`).
        13 => Some(PinCommand::PinKey),
        4 => Some(PinCommand::NextSubtitle),
        5 => Some(PinCommand::CaretUp),
        6 => Some(PinCommand::PageBack),
        7 => Some(PinCommand::CaretDown),
        8 => Some(PinCommand::PageOn),
        9 => Some(PinCommand::PageTop),
        10 => Some(PinCommand::PageBottom),
        11 => Some(PinCommand::FindNext),
        12 => Some(PinCommand::PlayRow),
        _ => None,
    }
}

/// Decodes a hook-counted Win-chord index (`crate::app::seam::PIN_WIN_CHORDS`: 0 minimize, 1/2
/// move to the display left/right, same order as `src/shell/key_input.rs::PinWinChord::counted`)
/// into the `PinCommand`.
///
/// CONTRACT: must stay in step with `PinWinChord::counted`; a chord counted into an index nothing
/// here names is swallowed for nothing.
pub(super) fn hook_pin_win_chord(chord: u8) -> Option<PinCommand> {
    match chord {
        0 => Some(PinCommand::Minimize),
        1 => Some(PinCommand::MoveToDisplay(PinSide::Left)),
        2 => Some(PinCommand::MoveToDisplay(PinSide::Right)),
        _ => None,
    }
}

/// `pinned_key_command(vk)`, dropping repeats (`lparam & KEY_REPEAT != 0`) of the
/// repeat-suppressed commands: `PinKey` and `TogglePlayback` (both `Space`) and `PlayRow`
/// (`Return`).
///
/// WHY: a held `Space` would flicker play/pause or close/reopen the pin at Windows' repeat rate; a
/// held `Return` would play the picked row repeatedly and, with no pick, re-open the file on every
/// repeat (no limit in a detached window). Arrows, page keys and `T` repeat. Mirrors
/// `src/shell/key_input.rs::pin_key_press_is_a_command`.
pub(super) fn pinned_key_down_command(vk: i32, lparam: isize) -> Option<PinCommand> {
    let command = pinned_key_command(vk)?;

    (!matches!(
        command,
        PinCommand::PinKey | PinCommand::TogglePlayback | PinCommand::PlayRow
    ) || lparam & KEY_REPEAT == 0)
        .then_some(command)
}

/// Message-class and Win-chord gate for the `WM_KEYDOWN | WM_SYSKEYDOWN` arm: returns the command a
/// key-down asks for, else `None`.
///
/// CONTRACT: `crate::app::seam::pin_key_message_acts(message)` gates the class (plain `WM_KEYDOWN`
/// only; `WM_SYSKEYDOWN` is swallowed with no command so `Alt+F4`/`Alt+Tab` never reach
/// `DefWindowProcW`), and `crate::shell::key_input::a_win_chord_takes(vk, win_down)` drops every
/// `Win`+arrow chord. `Win`+Down (minimize) and `Win`+Shift+Left/Right (move to display) are the
/// hook's own commands (`src/shell/key_input.rs::pin_win_chord`); the remaining `Win`+arrows are
/// swallowed uncounted (`PinWinChord::Swallowed`, Shell box arrangements the pin has no answer
/// to). The hook asks the same rules (`src/shell/key_input.rs::the_pin_answers_key`), so both
/// sides agree on what is answered and what is only swallowed.
pub(super) fn pinned_key_message_command(
    message: u32,
    vk: i32,
    lparam: isize,
    win_down: bool,
) -> Option<PinCommand> {
    if !crate::app::seam::pin_key_message_acts(message) {
        return None;
    }

    if crate::shell::key_input::a_win_chord_takes(vk, win_down) {
        return None;
    }

    pinned_key_down_command(vk, lparam)
}

/// The configured open-key binding (`pin_open_key`, default
/// `crate::config::config::DEFAULT_PIN_OPEN_KEY` = `enter`), parsed at the press.
///
/// CONTRACT: `parse_or_default` — empty/unparseable value or poisoned `CONFIG` lock -> default
/// (same spelling grammar as `pin_key`, `src/shell/key_binding.rs`). WHY read here instead of
/// packed in `src/shell/key_input.rs::refresh`: this window procedure may take `CONFIG`, a key-down
/// is once per press, and the hook only packs the keys it counts itself.
pub(super) fn pin_open_binding() -> crate::shell::key_binding::Binding {
    let configured = CONFIG
        .lock()
        .map(|config| config.pin_open_key.clone())
        .unwrap_or_else(|_| crate::config::config::DEFAULT_PIN_OPEN_KEY.to_string());
    crate::shell::key_binding::parse_or_default(
        &configured,
        crate::config::config::DEFAULT_PIN_OPEN_KEY,
    )
}

/// Whether `vk` is the main key of a configured open-key alternative with all its companions held
/// now (`packed_press_matches` polls `GetAsyncKeyState` at the message, not at the tick that
/// answers it — a chord's hand may have let go by then).
pub(super) fn pin_open_key_presses(vk: i32) -> bool {
    crate::shell::key_binding::packed_binding(&pin_open_binding())
        .iter()
        .any(|&packed| crate::shell::key_binding::packed_press_matches(packed, vk))
}

/// The configured pin-key binding (`pin_key`, default
/// `crate::shell::key_binding::DEFAULT_PIN_KEY` = `mouse3,space`), parsed at the press.
///
/// CONTRACT: same fallbacks as `pin_open_binding`. WHY read here: the hook's packed copy
/// (`src/shell/key_input.rs::PIN_CHORDS`) is the hook's to read.
pub(super) fn pin_key_binding() -> crate::shell::key_binding::Binding {
    let configured = CONFIG
        .lock()
        .map(|config| config.pin_key.clone())
        .unwrap_or_else(|_| crate::shell::key_binding::DEFAULT_PIN_KEY.to_string());
    crate::shell::key_binding::parse_or_default(
        &configured,
        crate::shell::key_binding::DEFAULT_PIN_KEY,
    )
}

/// Whether `vk` is the main key of a configured pin-key alternative with all companions held (see
/// `pin_open_key_presses`).
///
/// Used by `window_proc` to tell a `Space` that is the pin key from one that is only play/pause
/// (turns the mapped `TogglePlayback` into `PinKey`; see `PinCommand::PinKey`,
/// `PinCommand::TogglePlayback`).
pub(super) fn pin_key_presses(vk: i32) -> bool {
    crate::shell::key_binding::packed_binding(&pin_key_binding())
        .iter()
        .any(|&packed| crate::shell::key_binding::packed_press_matches(packed, vk))
}

/// Whether the configured open key includes a plain `Return` alternative: main key `VK_RETURN`
/// with companion count 0 (UNIT: packed layout bits 8..12 hold the companion count; see
/// `src/shell/key_binding.rs::packed_chord`).
///
/// CONTRACT: only this spelling falls through from `PinCommand::PlayRow` to the hand-over
/// (`src/ui/preview_window/pin_geometry.rs::pin_command_request`), which is what lets the hook road
/// (fixed `Return` -> `PlayRow`) open a file. A chorded `Return` is answered only in this window
/// procedure, where its companions are still known to be held.
pub(super) fn pin_open_includes_plain_enter() -> bool {
    crate::shell::key_binding::packed_binding(&pin_open_binding())
        .iter()
        .any(|&packed| {
            crate::shell::key_binding::packed_main(packed) == VK_RETURN.0 as i32
                && (packed >> 8) & 0xF == 0
        })
}

/// Converts window-client `(x, y)` to the media/frame point the handlers expect: subtracts
/// `pin.caption` for a standing pin whose chrome sits in bands around its media; returns the point
/// unchanged for a hover (`!pinned()`), a collapsed pin, or an overlay-chrome pin whose media
/// starts at the window's own top
/// (`src/ui/preview_window/pin_chrome_layout.rs::pin_overlay_chrome`). `Audio` has caption 0
/// (`pin_model::pinned_caption_height`), so its card also maps unchanged.
pub(super) fn media_point(x: i32, y: i32) -> (i32, i32) {
    // `pinned()` is a lock-free atomic read (`requests::pinned` -> `pin_window::pin_is_up_here`); no
    // pin lock is taken for a hover on this per-mouse-message path.
    if !pinned() {
        return (x, y);
    }

    // Caption offset only for a standing, non-overlay pin; a sound's caption is 0 and a collapsed
    // pin's bubble has no caption band.
    let band = pin_state().and_then(|pinned| {
        let pin = pinned.pin()?;
        (!pin.collapsed && !pin.overlay).then_some(pin.caption)
    });

    match band {
        Some(band) => (x, y - band),
        None => (x, y),
    }
}

/// Answers a close requested of one of this app's windows (Shell taskbar Close / Close all windows,
/// `WM_CLOSE`, `SC_CLOSE`, `WM_POWERBROADCAST`): ends the standing pin.
///
/// CONTRACT: detached viewer -> `ask_pin(PinCommand::Close)` (the caption cross's road:
/// `end_pin_state(Reason::Closed)`; `src/ui/preview_window/detach_open.rs::settle` then ends the
/// process once the pin is down); otherwise `request_pin_end()` -> `crate::app::seam::PIN_END_REQUESTED`
/// -> the loop ends the pin with `Reason::Asked`. WHY not `request_pin_end` when detached: a
/// detached loop swaps and ignores `PIN_END_REQUESTED`
/// (`src/ui/preview_window/event_loop.rs`), so the window would stay up.
pub(super) fn close_asked_of_the_window() {
    if crate::app::detach::is_detached() {
        ask_pin(PinCommand::Close);
        return;
    }

    request_pin_end();
}

pub(super) unsafe extern "system" fn window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // Trace messages only while a pin stands: this procedure also serves the hover preview window,
    // which wears no taskbar button; the film host traces its own proc the same way
    // (`pin_film_host::answer_a_host`, `pin_trace::note_a_message_of_a_window`).
    if pinned() {
        pin_trace::note_a_message_of_a_window("pin", hwnd, msg, wparam, lparam);
    }

    // First half of a Shell click on the pair's taskbar button while the pin holds the keyboard:
    // `src/ui/preview_window/pin_film_host.rs::note_the_app_was_taken_away_while_the_pin_held_the_keyboard`
    // notes only `WM_ACTIVATEAPP(0)` with `pin_is_focused()` and a `lParam` equal to the taskbar's
    // thread id (another program's thread means Alt-Tab, not a click). The caret is read at the
    // take-away because Windows has already removed it by the time activation arrives.
    pin_film_host::note_the_app_was_taken_away_while_the_pin_held_the_keyboard(msg, wparam, lparam);

    match msg {
        WM_DISPLAYCHANGE | WM_DPICHANGED => {
            // A pin survives a display/DPI change: nothing is hidden or stopped, the film host is
            // re-synced to the pin box, and the tick re-boxes the pin for its new display
            // (`src/ui/preview_window/pin_geometry.rs::replace_pinned_window`). A hover is torn down
            // (`reset_preview_after_display_change`) and the tick replays it at the pointer. Either
            // way `DISPLAY_RESET` drives the tick (`src/ui/preview_window/event_loop.rs`).
            if !pinned() {
                reset_preview_after_display_change(hwnd);
            } else {
                unsafe { pin_film_host::sync_film_host_from_pin(hwnd) };
            }
            DISPLAY_RESET.store(true, Ordering::Release);
            LRESULT(0)
        }
        WM_PIN_RELEASE_POINTER => {
            // Watchdog teardown (`src/ui/preview_window/tick.rs::spawn_pin_watchdog` ->
            // `pin_window::end_pin` with `Reason::Hung`) already cleared pin state and posted this
            // (`src/ui/preview_window/pin_window.rs::WM_PIN_RELEASE_POINTER`), because it must not
            // wait on the loop; the loop thread releases the capture its own window still holds.
            release_pin_capture(hwnd);
            LRESULT(0)
        }
        WM_DROPFILES => {
            // Only a standing pin accepts a drop: this procedure serves the hover preview window and
            // the real pin window (`src/ui/preview_window/pin_real_window.rs::REAL_PIN_CLASS`), not
            // the collapsed bubble (its `pin_bubble_proc` has its own `WM_DROPFILES` arm), and with
            // no pin there is nothing to show a file.
            //
            // `pin_drop::take_drop` consumes the `HDROP` and calls `DragFinish` (the list belongs to
            // this thread); only the path is stored in `pin_drop::PIN_DROP` with the current
            // collapsed state. Planning, loading and installing a pick happen on the loop's next
            // tick, so wake it (`crate::app::seam::wake_preview_loop`). Nothing is passed to
            // `DefWindowProcW`.
            if pinned() {
                let path = pin_drop::take_drop(HDROP(wparam.0 as _));
                if let Some(path) = path {
                    if let Ok(mut slot) = pin_drop::PIN_DROP.lock() {
                        *slot = Some(pin_drop::DroppedOn {
                            path,
                            put_away: pin_is_collapsed(),
                        });
                    }
                    crate::app::seam::wake_preview_loop();
                }
            }
            LRESULT(0)
        }
        WM_ACTIVATE => {
            // Chrome-road taskbar click while the pin is in front: queues `MinimizeTo(Taskbar)` and
            // swallows on `WA_ACTIVE | WA_CLICKACTIVE`
            // (`src/ui/preview_window/pin_film_host.rs::answer_a_click_on_the_chromes_button`).
            // Checked before the `WA_INACTIVE` work; anything else returns `None` and falls through.
            if let Some(answer) = pin_film_host::answer_a_click_on_the_chromes_button(msg, wparam) {
                return answer;
            }

            // Losing focus drops the keyboard claim (`pin_model::pin_release_focus`) and closes the
            // card menu: nothing now in front was clicked on the pin, so a menu left up goes away
            // with the activation (`pin_menu::close_pin_menu`).
            if wparam.0 as u32 == WA_INACTIVE {
                pin_release_focus();
                close_pin_menu(hwnd);
            }

            // Activating this window does not activate the engine page (a top-level window of its
            // own), so re-place the band's siblings when an engine page stands in the band: the
            // page is shown and raised above the pin the activation just raised
            // (`src/ui/preview_window/pin_lifecycle.rs::place_pinned_siblings`,
            // `src/engines/webview_preview/host.rs::Host::put_window`). Fires for Alt+Tab, taskbar
            // button clicks and chrome clicks alike (`WA_ACTIVE | WA_CLICKACTIVE`).
            if matches!((wparam.0 & 0xFFFF) as u32, WA_ACTIVE | WA_CLICKACTIVE)
                && engine_page_in_the_band().is_some()
            {
                place_pinned_siblings();
            }
            LRESULT(0)
        }
        WM_KEYDOWN | WM_SYSKEYDOWN => {
            // A key reaches this arm only when Windows routed it to this focused pin window; while
            // the pin is not focused no key arrives and Explorer keeps its own keys. Answered keys
            // are queued as `PinCommand`s via `ask_pin` (the loop owns media and players; see
            // `src/ui/preview_window/pin_geometry.rs::pin_command_request`).
            //
            // Message class and Win chords go through the same rules the keyboard hook uses
            // (`pinned_key_message_command`), because the hook stands in for this window while the
            // caret is in the pin's player window: only plain `WM_KEYDOWN` is a command;
            // `WM_SYSKEYDOWN` (`Alt+F4`, `Alt+Tab`) is swallowed with no command, and `Win`+arrows
            // are dropped by `a_win_chord_takes`. None of them may reach `DefWindowProcW`.
            //
            // A non-modifier key closes an open card menu first; `Esc` with the menu up is then
            // swallowed (it closes the menu, not the pin; the bubble proc does the same). Modifiers
            // are skipped: `Ctrl` is the chord for `Ctrl`+right-click with `Plain Right Click
            // Navigates` on, and a held modifier repeats its key-down, which would dismiss the
            // panel it just opened.
            let key = wparam.0 as i32;
            let held_modifier = key == VK_CONTROL.0 as i32
                || key == VK_LCONTROL.0 as i32
                || key == VK_RCONTROL.0 as i32
                || key == VK_SHIFT.0 as i32
                || key == VK_LSHIFT.0 as i32
                || key == VK_RSHIFT.0 as i32
                || key == VK_MENU.0 as i32
                || key == VK_LMENU.0 as i32
                || key == VK_RMENU.0 as i32;
            let menu_was_up = if held_modifier {
                false
            } else {
                close_pin_menu(hwnd)
            };
            if menu_was_up && key == VK_ESCAPE.0 as i32 {
                return LRESULT(0);
            }

            // Find bar open: it owns every key. The hook passes all keys on while a text field is
            // up (`crate::app::seam::publish_find_bar_up`, `PIN_FIND_BAR_UP`) so `TranslateMessage`
            // can make the `WM_CHAR` of the arm below. `text_find::key_edit` handles Esc,
            // Enter/Shift+Enter, F3, Up/Down history, Left/Right, Home/End, Backspace/Delete and
            // Ctrl chords (`text_find::key_edit_with`); every other key is swallowed here and
            // reaches neither a page table nor `DefWindowProcW`.
            if text_find::is_open() {
                if let Some(edit) = text_find::key_edit(wparam.0 as i32) {
                    text_find::note(edit);
                }
                return LRESULT(0);
            }

            // Playlist band search field has the caret (`crate::app::seam::PIN_PLAYLIST_SEARCH_UP`):
            // asked of the same edit table; `pin_playlist::key_while_the_search_has_focus` takes
            // Esc (clear query + leave), Enter (leave), Backspace/Delete, Left/Right, Home/End,
            // Ctrl+A and Ctrl+V, and returns false for the rest (Up/Down, F3, Ctrl+C/X/Z/Y) so the
            // pin's own table still steps the list. Characters arrive as `WM_CHAR` below because
            // the hook stood down (`crate::app::seam::publish_playlist_search_up`).
            if pin_playlist::key_while_the_search_has_focus(wparam.0 as i32) {
                render_layered_preview(hwnd);
                return LRESULT(0);
            }

            // Ctrl+F over an open band focuses the band's search field
            // (`pin_playlist::focus_the_search` returns false without a band). Answered here rather
            // than as a `PinCommand` because it moves a caret, not the walk; swallowed so the
            // control character `TranslateMessage` makes for it is dropped by the `WM_CHAR` arm.
            if wparam.0 as i32 == VK_F.0 as i32
                && text_selection::control_is_down()
                && pin_playlist::focus_the_search()
            {
                render_layered_preview(hwnd);
                return LRESULT(0);
            }

            // Open key (`pin_open_key`, asked before the pin's key table): a non-repeat press asks
            // for `OpenWithDefaultApp` (open with default app + hand-off + `request_pin_end`; see
            // `src/ui/preview_window/pin_walk.rs::open_the_pinned_file`). Plain `Return` is excluded
            // here: it reaches the loop as `PlayRow` on both roads, which falls through to the same
            // hand-over only when no playlist row was picked (`pin_command_request`).
            // `a_win_chord_takes` keeps a `Win`+arrow from opening.
            // LIMIT: a rebound open key is answered only on this window-proc road (caret in the pin
            // window); the hook's `PIN_KEY_COMMANDS` table is fixed, so the hook road can open only
            // while the binding includes plain `Return` (`pin_open_includes_plain_enter`).
            let open_vk = wparam.0 as i32;
            let open_pressed = lparam.0 & KEY_REPEAT == 0
                && pin_open_key_presses(open_vk)
                && !(open_vk == VK_RETURN.0 as i32 && pin_open_includes_plain_enter())
                && !crate::shell::key_input::a_win_chord_takes(
                    open_vk,
                    crate::shell::explorer_hook::a_win_key_is_down(),
                );
            if open_pressed {
                ask_pin(PinCommand::OpenWithDefaultApp);
            } else if let Some(command) = pinned_key_message_command(
                msg,
                wparam.0 as i32,
                lparam.0,
                crate::shell::explorer_hook::a_win_key_is_down(),
            ) {
                // `Space` where it is also the pin key is the pin key's own press (`PinKey`), not
                // the play/pause `TogglePlayback` (`PinCommand::PinKey`).
                let command = if matches!(command, PinCommand::TogglePlayback)
                    && pin_key_presses(wparam.0 as i32)
                {
                    PinCommand::PinKey
                } else {
                    command
                };
                ask_pin(command);
            }

            // Swallow everything (no `DefWindowProcW`): a Space is answered by the loop or is a
            // no-op on non-media pins, and letting `DefWindowProcW` beep for a swallowed key would
            // sound out of an invisible window.
            LRESULT(0)
        }
        WM_CLOSE => {
            // Never let `DefWindowProcW` destroy the window: this procedure serves the hover preview
            // window (lives for the process) and the real pin window (destroyed only by
            // `pin_real_window::destroy_real_pin_window` on the loop's road). A close ends the
            // standing pin (`close_asked_of_the_window`: `PinCommand::Close` when detached, else
            // `request_pin_end`); on a hover (no pin, no claim) it is a no-op.
            if pinned() {
                close_asked_of_the_window();
            }
            LRESULT(0)
        }
        WM_SYSCOMMAND => {
            // Only `SC_CLOSE` is a close; mask with `0xFFF0` (low 4 bits are app flags; same mask
            // as `src/ui/preview_window/pin_taskbar.rs::pin_taskbar_proc`). Treating every system
            // command as a close broke `Win`+D: Show Desktop sends `SC_MINIMIZE` to the pin's own
            // window (`WS_MINIMIZEBOX`; see `src/ui/preview_window/pin_real_window.rs::real_pin_style`),
            // which must fall through to `DefWindowProcW` like any ordinary window.
            //
            // The taskbar stand-in (`pin_taskbar::pin_taskbar_proc`) handles its own commands:
            // `SC_RESTORE`/`SC_MINIMIZE` -> `pin_taskbar::handle_taskbar_restore` (asks the pin
            // back or shows it), `SC_CLOSE`/`WM_CLOSE` -> close the stand-in and `PinCommand::Close`.
            if (wparam.0 & 0xFFF0) as u32 == SC_CLOSE {
                if pinned() {
                    close_asked_of_the_window();
                }
                return LRESULT(0);
            }

            // A Shell minimize of this window (either `SC_MINIMIZE` or `WM_SIZE`/`SIZE_MINIMIZED`) is
            // the pair being put down when this is the chrome of a film-host pin: the chrome is
            // owned by the film host when one is up (`pin_film_host::own_the_pin_window`) and never
            // a tool window, so the Shell may list it beside that host and a real click has been
            // seen driving it. Queue the pin's own `MinimizeTo(Taskbar)` and do not call
            // `DefWindowProcW`: a native minimize would take the window down while pin state still
            // believes it is up (`pin_film_host::the_shell_put_the_chrome_down`).
            if pin_film_host::the_shell_put_the_chrome_down(msg, wparam) {
                note_pin_trace!(
                    "pin decision the shell's minimize of the chrome: the taskbar minimize is queued"
                );
                ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
                return LRESULT(0);
            }

            // `SC_MAXIMIZE`/`SC_RESTORE` of this window is the pin's own box toggle, not a native
            // window box: a native box is unknown to pin state (no `pin.restore`/`pin.bound`
            // update; see `pin_geometry::toggle_pin_maximized`). Queue `PinCommand::Maximize` (one
            // command toggles both ways) only in the direction that changes state and swallow it;
            // every other system command reaches `DefWindowProcW` below.
            let maximized = pin_state()
                .and_then(|pinned| pinned.pin().map(|pin| pin.restore.is_some()))
                .unwrap_or(false);
            match (wparam.0 & 0xFFF0) as u32 {
                SC_MAXIMIZE if !maximized => {
                    note_pin_trace!(
                        "pin decision the window was asked to maximize: the pin's own maximize is queued"
                    );
                    ask_pin(PinCommand::Maximize);
                    return LRESULT(0);
                }
                SC_RESTORE if maximized => {
                    note_pin_trace!(
                        "pin decision the window was asked to restore: the pin's own restore is queued"
                    );
                    ask_pin(PinCommand::Maximize);
                    return LRESULT(0);
                }
                _ => {}
            }

            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_SIZE => {
            // A taskbar-minimized own-window pin restored by the Shell sends `WM_SIZE`/`SIZE_RESTORED`:
            // `src/ui/preview_window/pin_lifecycle.rs::the_pin_came_back` queues
            // `PinCommand::CameBack` (`restore_pin(.., PinRestore::TheShell)`); the same helper
            // serves the film host's road.
            the_pin_came_back(hwnd, msg, wparam);

            // `WM_SIZE`/`SIZE_MINIMIZED` is the same Shell put-down as `WM_SYSCOMMAND`/`SC_MINIMIZE`
            // above: queue the pin's taskbar minimize and swallow, for the same reason
            // (`pin_film_host::the_shell_put_the_chrome_down`).
            if pin_film_host::the_shell_put_the_chrome_down(msg, wparam) {
                note_pin_trace!(
                    "pin decision the shell's minimize of the chrome: the taskbar minimize is queued"
                );
                ask_pin(PinCommand::MinimizeTo(PinMinimizeTo::Taskbar));
                return LRESULT(0);
            }

            // Keep the persisted Info Panel in line with the pin's visibility/geometry on minimize,
            // restore and Shell put-down as well as on move (`pin_info_panel::sync`).
            pin_info_panel::sync();

            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_MOVE | WM_WINDOWPOSCHANGED => {
            // Moving a window repaints nothing, so no paint road runs: move/hide the caption popup
            // (`pin_chrome_strips::follow_the_pin`) and the persisted Info Panel
            // (`pin_info_panel::follow_pin`) here, and keep a film host synced to the pin box.
            // Covers move, maximize, restore, minimize and off-screen.
            pin_chrome_strips::follow_the_pin(hwnd);
            pin_info_panel::follow_pin();
            if pinned() {
                unsafe { pin_film_host::sync_film_host_from_pin(hwnd) };
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CHAR => {
            // Find bar open: a typed character (one UTF-16 code unit from `TranslateMessage` in the
            // loop; `text_find::typed_character` drops control chars and surrogates) is queued into
            // the bar and swallowed; nothing reaches the key table.
            if text_find::is_open() {
                if let Some(character) = text_find::typed_character(wparam.0) {
                    text_find::note(FindEdit::Typed(character));
                }
                return LRESULT(0);
            }

            // Playlist band search field has the caret: the second text field of this window, fed
            // from the same `WM_CHAR` code units (`pin_playlist::type_into_the_search`); a code
            // unit that is not a standalone char is dropped by `text_find::typed_character`.
            // Repaint at once.
            if pin_playlist::search_has_focus() {
                if let Some(character) = text_find::typed_character(wparam.0) {
                    pin_playlist::type_into_the_search(character);
                    render_layered_preview(hwnd);
                }
                return LRESULT(0);
            }

            // Swallow every other character: the key-down arm already answered the key, and
            // `DefWindowProcW` would beep or type where there is no caret.
            LRESULT(0)
        }
        WM_SETCURSOR => {
            // Pinned window: let the pin pick the cursor for the pointer's place (edge/corner resize,
            // move/pan, playlist band); `WM_SETCURSOR`'s `lParam` has no point (hit-test code low
            // word, mouse message high word), so `pin_drag::pinned_set_cursor` polls `GetCursorPos`
            // and the live window rect. Returning 1 stops `DefWindowProcW` setting the class cursor.
            if pinned() && pinned_set_cursor(hwnd) {
                return LRESULT(1);
            }

            // Force the arrow instead of leaving the last cursor shape: answering this message
            // without `SetCursor` keeps whatever a previous window set (a hover once wore a pin
            // edge's diagonal).
            if let Ok(cursor) = LoadCursorW(None, IDC_ARROW) {
                SetCursor(cursor);
            }
            LRESULT(1)
        }
        WM_LBUTTONDOWN => {
            let (x, y) = message_point(lparam);
            // A press on the pin window forgets the persisted Info Panel's text selection so a later
            // Ctrl+C copies the pin's own selection (`pin_info_panel::clear_selection`).
            pin_info_panel::clear_selection();
            // Screen point of the press for the card menu, whose panels live in their own overlay
            // window (`src/ui/preview_window/pin_menu_window.rs`); `pin_input::client_to_screen`
            // returns the point unchanged on failure (tests/stand-in).
            let (screen_x, screen_y) = client_to_screen(hwnd, x, y);
            // Captured press aimed outside the open menu's rows (another app, the taskbar): close
            // the menu and swallow the press — no focus and no drag for a hand that is elsewhere
            // (`pin_menu::pin_menu_is_open`, `pin_menu_point_is_outside`).
            if pin_menu_is_open() && pin_menu_point_is_outside(screen_x, screen_y) {
                close_pin_menu(hwnd);
                return LRESULT(0);
            }

            // The press takes the keyboard for the pin (`pin_model::pin_take_focus`), and the
            // pointer work must run first: `pin_input::press_the_pin` handles the document viewer
            // press, volume popup, chrome arms and drag/resize start (capture taken), then takes
            // focus — `SetForegroundWindow`/`SetFocus` can synchronously deliver messages back into
            // this thread and walk the listing behind the pin, so a hand already moving needs its
            // drag begun first.
            //
            // Trace line: every press arm on a pin is silent from the OS's view; a press with no
            // `band ... asked of ...` line after it (`pin_film_host::place_the_pin_in_the_band`,
            // called by `pin_drag::begin_pin_drag`) was taken by an arm above the media. Logs the
            // point, pinned/answered/dragging and the chrome caption/bar flags.
            let (answered, dragging, chrome) = {
                let answered = pinned()
                    && unsafe { press_the_pin(hwnd, x, y, &Win32PinWindow, !pin_is_focused()) };
                let (dragging, chrome) = pin_state()
                    .and_then(|pinned| {
                        pinned.pin().map(|pin| {
                            (pin.dragging.is_some(), (pin.chrome.caption, pin.chrome.bar))
                        })
                    })
                    .unwrap_or((false, (false, false)));
                (answered, dragging, chrome)
            };
            note_pin_trace!(
                "pin press {},{} pinned {} answered {} dragging {} chrome {}/{}",
                x,
                y,
                pinned() as u8,
                answered as u8,
                dragging as u8,
                chrome.0 as u8,
                chrome.1 as u8,
            );
            if answered {
                return LRESULT(0);
            }

            // Find bar card floats over the page's top-right corner: a press it holds
            // (`text_find::press`: records the press on the card and never reaches the page
            // below) is answered here.
            if text_find::press(x, y) {
                // Capture while a card control or the query is held
                // (`text_find::a_control_is_held`), so a hand that slides off the card still
                // releases here (`text_find::release`); a query press also starts a drag
                // (`text_find::drag`).
                if text_find::a_control_is_held() {
                    let _ = SetCapture(hwnd);
                }
                // A query press moves the caret without changing the query, so no other repaint is
                // owed; draw the caret now.
                render_layered_preview(hwnd);
                return LRESULT(0);
            }

            // Media handlers get the frame point (`media_point`, caption subtracted): inside the
            // scrollbar track a press starts a scrollbar drag (capture + immediate scroll);
            // elsewhere on a text preview it starts a selection (capture + repaint). See
            // `pointer::text_scroll_drag_target`, `text_selection::begin_text_selection`.
            let (media_x, media_y) = media_point(x, y);
            if let Some(first_line) = text_scroll_drag_target(media_x, media_y) {
                set_text_scroll_dragging(true);
                let _ = SetCapture(hwnd);
                scroll_text_preview(hwnd, first_line);
            } else if begin_text_selection(media_x, media_y) {
                let _ = SetCapture(hwnd);
                repaint_text_preview(hwnd);
            }
            LRESULT(0)
        }
        WM_MOUSEMOVE => {
            // Model band drag: moves come only from the window that took the down and end when the
            // button level is up (`f3d_player::answer_a_models_band`).
            if pinned() {
                if let Some(answer) =
                    unsafe { f3d_player::answer_a_models_band(hwnd, msg, wparam, lparam) }
                {
                    return answer;
                }
            }
            let (x, y) = message_point(lparam);
            if pinned() {
                pinned_mouse_move(hwnd, x, y);
            }
            // Find bar query drag: only where the card took the press; repaint only when the caret
            // moved (`text_find::drag`).
            if text_find::drag(x) {
                render_layered_preview(hwnd);
            }
            let (media_x, media_y) = media_point(x, y);
            if is_text_scroll_dragging() {
                if let Some(first_line) = drag_target_for_y(media_y) {
                    scroll_text_preview(hwnd, first_line);
                }
            } else if extend_text_selection(media_x, media_y) == Some(true) {
                repaint_text_preview(hwnd);
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            // Release ending a model-band drag is answered here whatever window holds the pointer,
            // before the pin's own arms (`f3d_player::answer_a_models_band`).
            if pinned() {
                if let Some(answer) =
                    unsafe { f3d_player::answer_a_models_band(hwnd, msg, wparam, lparam) }
                {
                    return answer;
                }
            }
            let (x, y) = message_point(lparam);
            // Find-bar card release comes before the pin's own arms: the card owns the press, a
            // chevron hold stops here, and the capture the press took is returned before
            // `pinned_release` can see it (`text_find::release`, then `release_pin_capture`,
            // repaint, swallow).
            if text_find::release() {
                release_pin_capture(hwnd);
                render_layered_preview(hwnd);
                return LRESULT(0);
            }
            if pinned() && pinned_release(hwnd, x, y, &Win32PinWindow) {
                return LRESULT(0);
            }
            if set_text_scroll_dragging(false) || end_text_selection() {
                let _ = ReleaseCapture();
            }
            // Last-resort capture release, after every owning arm declined (`pinned_release`):
            // guarded by `GetCapture() == hwnd` (`pin_geometry::release_pin_capture`), it frees a
            // capture no arm owns (pin rebuilt under the hand, teardown, watchdog, pin already gone).
            // A leaked capture routes every desktop mouse message to this window.
            release_pin_capture(hwnd);
            LRESULT(0)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_CAPTURECHANGED => {
            // Capture lost: release any find-card press/hold so no chevron keeps stepping, no query
            // drag keeps growing and no button stays drawn held (`text_find::release`).
            if text_find::release() {
                render_layered_preview(hwnd);
            }
            // Trace who took the pointer while a pin drag is in hand (`lParam` = gaining window;
            // `pin_drag::pin_is_dragging`, `pin_drag::left_button_down` is the hook-published level).
            if pinned() && pin_is_dragging() {
                note_pin_trace!(
                    "the pointer was taken from the pin while a drag was in hand, by {:?} (button down {})",
                    HWND(lparam.0 as *mut _),
                    left_button_down() as u8
                );
            }
            // Settle every captured pin gesture (`pin_drag::pin_capture_lost`): `ReleaseCapture`
            // re-enters here synchronously from this app's own release roads (which took their state
            // first); a foreign capture loss clears the drag unless the button is still down.
            pin_capture_lost(&Win32PinWindow);
            LRESULT(0)
        }
        WM_RBUTTONDOWN => {
            // Right-click on a pin: the window's own card menu at the asked point (card rows:
            // `pin_menu::pinned_menu_paint` gives a sound card `menu_rows`, other kinds page-own
            // rows plus `bubble_menu_chrome_rows`). The press does not dismiss the preview. Not
            // pinned (hover): falls to `DefWindowProcW`; a hover has no right-click menu (a hover
            // text preview is look-only: no `text_state`, so `TEXT_PREVIEW_HOLDING` is false there;
            // see `WM_RBUTTONUP`).
            //
            // With `Pin Mode -> QoL -> Plain Right Click Navigates` on
            // (`config.pin_ctrl_right_click_menu`, default off) a plain right-click navigates Body
            // zones and Ctrl+right-click opens the menu; caption, whole sound card, pinned text
            // page (archive listing included) and the full-mode Chromium PDF band stay the menu's,
            // the transport bar stays the player's (`None`), and a model band is f3d's
            // (`pin_menu::pin_right_click_answer` answers all of it).
            if pinned() {
                let (x, y) = message_point(lparam);
                // Screen point for the menu overlay window.
                let (menu_x, menu_y) = client_to_screen(hwnd, x, y);
                // Captured right-click aimed outside the open menu's rows puts the menu away
                // rather than moving it: the panel belongs to the screen, and a point holding no
                // row is a hand that has left (`pin_menu::pin_menu_point_is_outside`).
                if pin_menu_is_open() && pin_menu_point_is_outside(menu_x, menu_y) {
                    close_pin_menu(hwnd);
                    return LRESULT(0);
                }
                // Transport bar -> `pin_right_click_page` returns None (the player's own strip); a
                // pinned text page -> the window's own `Text` page with its commands above the
                // rows.
                //
                // Model band: f3d's pointer, so right press/drag/release are the engine's and this
                // window keeps no menu there (`pin_menu::pin_band_is_the_models`); the caption
                // above stays the chrome's and answers through the menu below.
                if pin_band_is_the_models(y) {
                    unsafe { f3d_player::press_the_models_band_with(hwnd, x, y, msg) };
                    return LRESULT(0);
                }
                let width = pinned_caption_geometry()
                    .map(|caption| caption.width)
                    .unwrap_or(0);
                match pin_right_click_answer(
                    x,
                    y,
                    width,
                    text_selection::control_is_down(),
                    pin_ctrl_right_click_menu(),
                ) {
                    Some(PinRightClickAnswer::Menu(page)) => {
                        // Caption's written line (name or facts after it) opens `CAPTION_COPY_ROWS`
                        // (path, filename, details, rule) above the window rows; the rest of the
                        // caption stays `Chrome` (`pin_input::pinned_caption_text_at`).
                        let page = if page == PinMenuPage::Chrome
                            && pinned_caption_text_at(x, y).is_some()
                        {
                            PinMenuPage::CaptionText
                        } else {
                            page
                        };
                        open_pin_menu(hwnd, menu_x, menu_y, page)
                    }
                    Some(PinRightClickAnswer::Command(command)) => ask_pin(command),
                    None => {}
                }
                return LRESULT(0);
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_MBUTTONDOWN => {
            // A middle press while the menu is up closes it wherever it landed: the menu is
            // answered press by press and no row is a middle press's.
            if pin_menu_is_open() {
                close_pin_menu(hwnd);
                return LRESULT(0);
            }
            // Over a model band a middle press is f3d's (pans by its own style); forwarded with
            // `f3d_player::press_the_models_band_with`. Anywhere else it falls to `DefWindowProcW`.
            if pinned() {
                let (x, y) = message_point(lparam);
                if pin_band_is_the_models(y) {
                    unsafe { f3d_player::press_the_models_band_with(hwnd, x, y, msg) };
                    return LRESULT(0);
                }
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_MBUTTONUP => {
            // Release ending a model-band middle press (`f3d_player::answer_a_models_band`).
            if pinned() {
                if let Some(answer) =
                    unsafe { f3d_player::answer_a_models_band(hwnd, msg, wparam, lparam) }
                {
                    return answer;
                }
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_RBUTTONUP => {
            // Release ending a model-band right press (`f3d_player::answer_a_models_band`).
            if pinned() {
                if let Some(answer) =
                    unsafe { f3d_player::answer_a_models_band(hwnd, msg, wparam, lparam) }
                {
                    return answer;
                }
            }
            let (x, y) = message_point(lparam);
            // GOTCHA: dead hover-menu road, kept only so `text_selection::show_text_preview_menu`
            // (and its `ID_TEXT_PREVIEW_*` ids) stays referenced and `clippy -- -D warnings` stays
            // green. `TEXT_PREVIEW_HOLDING` is published from `CURRENT_MEDIA.text_state`
            // (`pointer.rs::publish_pointer_hold`); `text_state` is built only when
            // `options.full_mode` (`load.rs::painted_text_media`) and `current_text_options` sets
            // `full_mode = pinned()` (`media_data.rs`), so holding is only ever true while
            // `pinned()`: a pinned text page opens its own menu (`pin_menu::pin_right_click_page`
            // `Text` page) on `WM_RBUTTONDOWN`, and hover shows are suppressed while a pin stands
            // (`requests.rs::show_preview`). A hover text preview is look-only (no selection, no
            // menu), so `TEXT_PREVIEW_HOLDING && !pinned()` is unreachable in steady state;
            // removing this branch needs `show_text_preview_menu` plus the two `ID_TEXT_PREVIEW_*`
            // constants deleted from `text_selection.rs` in the same change.
            if TEXT_PREVIEW_HOLDING.load(Ordering::Acquire) && !pinned() {
                show_text_preview_menu(hwnd, x, y);
            }
            LRESULT(0)
        }
        WM_POWERBROADCAST => {
            let power_event = wparam.0 as u32;
            match power_event {
                PBT_APMRESUMEAUTOMATIC | PBT_APMRESUMESUSPEND => {
                    // Resume from sleep: DWM restarted and destroyed the layered window's
                    // composition surface. Drop the custom preview (program + its DWM thumbnail
                    // registration belong to the old compositor; `custom_preview::hide`), reset the
                    // hover (`reset_preview_after_display_change` also hides the engine page), and
                    // flag `RESUME_FROM_SLEEP` so the loop clears hover state for a fresh hover
                    // (`src/ui/preview_window/event_loop.rs`).
                    custom_preview::hide();
                    reset_preview_after_display_change(hwnd);
                    RESUME_FROM_SLEEP.store(true, Ordering::Release);
                }
                PBT_APMSUSPEND | PBT_APMSTANDBY => {
                    // Suspend/standby: same teardown to release players and background decode before
                    // sleep.
                    custom_preview::hide();
                    reset_preview_after_display_change(hwnd);
                }
                _ => {}
            }

            // A pin does not survive either half of the power event: the reset above hides its
            // surfaces and drops its media, so end it through `close_asked_of_the_window` (detached
            // -> `PinCommand::Close`; otherwise `request_pin_end()` -> `crate::app::seam::PIN_END_REQUESTED`
            // -> the loop ends it with `Reason::Asked` on its next tick).
            if pinned() {
                close_asked_of_the_window();
            }
            LRESULT(0)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let _ = BeginPaint(hwnd, &mut ps);
            render_layered_preview(hwnd);
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        // `WM_DWMSENDICONICTHUMBNAIL` / `WM_DWMSENDICONICLIVEPREVIEWBITMAP`: Shell asks for a taskbar
        // button's still (iconic thumbnail / Aero Peek) while the window is down.
        // `pin_taskbar_mirror::answer_a_thumbnail_ask` / `answer_a_live_preview_ask` hand over
        // `PIN_PICTURE` (captured while the pin window is still visible, before collapse); with no
        // picture held (always on the hover window) they call nothing and the Shell keeps its own
        // fallback.
        windows::Win32::UI::WindowsAndMessaging::WM_DWMSENDICONICTHUMBNAIL => {
            pin_taskbar_mirror::answer_a_thumbnail_ask(hwnd, lparam)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_DWMSENDICONICLIVEPREVIEWBITMAP => {
            pin_taskbar_mirror::answer_a_live_preview_ask(hwnd)
        }
        windows::Win32::UI::WindowsAndMessaging::WM_DESTROY => LRESULT(0),
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}
