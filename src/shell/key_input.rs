//! System-wide keyboard watcher for the pin key, the preview shortcut, the trigger key and the keys
//! a standing pin answers.
//!
//! CONTRACT:
//! - Pin key (`PIN_CHORDS`): counted in every standing viewer block and never swallowed, unless its
//!   main key is also a `PIN_KEY_COMMANDS` key and the caret is in the pin's window — then the
//!   pin-table command owns the press (`should_count_pin_press`; `Space` -> `PIN_COMMAND_PIN_KEY`).
//!   What a counted press does is the loop's (`crate::app::seam::PIN_PRESSES`: a hover raises a
//!   pin, a collapsed bubble brings it back).
//! - Preview shortcut (`TOGGLE_CHORDS`): counted wherever pressed, never swallowed.
//! - Keys of `PIN_KEY_COMMANDS` (arrows, `Esc`, `Space`, `T`, `PageUp`, `PageDown`, `Home`, `End`, `F3`, `Return`): swallowed
//!   and counted as commands only while the caret is in one of this pin's two windows
//!   (`pin_owns_caret`) and no text field is up; elsewhere they are passed on and are the
//!   foreground window's. A document window keeps its keys except the prioritized pin key
//!   (`pin_shortcut_is_the_pins_in_a_document`).
//! - Trigger key (`TRIGGER_CHORDS`): latched only, never counted or swallowed.
//!
//! WHY pin-table keys are swallowed too: the pin's own window already eats them when focused (its
//! `WM_KEYDOWN` arm returns without `DefWindowProcW`), so swallowing costs nothing while focused
//! and makes them work when the caret is elsewhere. A pinned video is the case:
//! `src/ui/preview_window/pin_playback.rs::restart_pinned_player` starts a new player whose window
//! exists briefly before `src/ui/preview_window/ffplay_window.rs::apply_noactivate_to_hwnd` applies
//! `WS_EX_NOACTIVATE`; if it took the caret, arrows would reach FFmpeg's player (left/right seek by
//! 10 s, up/down by 60 s — `seek_pinned_playback`) and scrub the film instead of walking the folder.
//! The swallow is what stops FFmpeg's player ever seeing them.
//!
//! GOTCHA: not a global remap — a key typed into whatever window is behind the pin stays that
//! window's (`pin_owns_caret` false).
//!
//! GOTCHA: a text field up (`PIN_FIND_BAR_UP`, `PIN_PLAYLIST_SEARCH_UP`) makes `the_pin_answers_key`
//! return `PassedOn` for every message: the field's characters are the `WM_CHAR` that
//! `TranslateMessage` makes after the hook, so a swallowed `Space`/`T` would never reach the query.
//! The pin window answers the keys instead: the find bar's table (`text_find::key_edit_with` in
//! `src/ui/preview_window/`) swallows every key while the bar is open, and the playlist search field
//! answers its editing keys before falling through to the pin's own table
//! (`pin_playlist::key_while_the_search_has_focus`). Win chords are checked before the field gate
//! in `key_hook_proc`, so they are still swallowed and counted while a field is up.

#[cfg(test)]
use crate::app::seam::PIN_KEY_COUNTED;
use crate::engines::pdf_viewer::a_documents_window;
use crate::shell::explorer_hook::{a_win_key_is_down, the_shift_key_is_down};
use crate::CONFIG;
use std::sync::atomic::{AtomicBool, AtomicU32, AtomicU64, Ordering};
use std::sync::OnceLock;
use std::time::Instant;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::UI::Input::KeyboardAndMouse::{VK_CONTROL, VK_MENU};
use windows::Win32::UI::WindowsAndMessaging::{
    CallNextHookEx, GetCursorPos, GetForegroundWindow, HC_ACTION, KBDLLHOOKSTRUCT, WH_KEYBOARD_LL,
    WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP,
};

/// The pin key's chords, packed by `crate::shell::key_binding::packed_binding`; a slot is 0 when
/// unbound. Read lock-free by the hook (a low-level hook may not take a lock).
static PIN_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// `Pin Mode → Shortcuts → Prioritize Shortcuts` as `refresh` last read it: when true, a press of
/// the pin key is the pin's inside a document window too, where the hook otherwise stands down and
/// lets the page have its Space (`key_hook_proc`'s `a_documents_window` branch).
/// WHY an atomic here: a low-level hook may not lock `CONFIG`, and only this process's hook reads it.
static PIN_SHORTCUTS_PRIORITIZE: AtomicBool = AtomicBool::new(false);

/// The preview shortcut's chords, packed like `PIN_CHORDS`; read lock-free by the hook. A mouse
/// button bound here is counted by the mouse hook instead (`note_toggle_mouse_button`,
/// `src/shell/wheel_input.rs::wheel_hook_proc`): a button never reaches the keyboard hook.
static TOGGLE_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// The trigger key's chords, packed like `PIN_CHORDS`; read by the hook latch
/// (`TRIGGER_MAIN_DOWN`) and by the tick's poll (`trigger_is_held`).
static TRIGGER_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// Bit per `TRIGGER_CHORDS` slot whose main key the hook last saw down.
/// WHY latch + poll (`read_trigger_is_held`): a remap program between keyboard and desktop
/// (AutoHotkey, PowerToys' Keyboard Manager, a vendor driver) can hide the key from
/// `GetAsyncKeyState` or from this hook. `read_trigger_is_held` answers true when the poll says the
/// chord is held, or when a latched chord's companions are held and its `TRIGGER_LAST_EDGE_MS` age
/// is under `A_LATCH_RESYNCS_AFTER_MS`; otherwise it clears the stale latch and returns the poll.
static TRIGGER_MAIN_DOWN: AtomicU32 = AtomicU32::new(0);

/// UNIT: ms on `TRIGGER_CLOCK_ORIGIN` (`this_runs_ms`) of the last trigger-chord edge, press or
/// release (`note_trigger_edge`); 0 = never stamped (`edge_ago`).
static TRIGGER_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

/// WHY `OnceLock<Instant>`: `refresh` starts the one clock so `this_runs_ms` never creates a clock
/// on the hook path. Unset before `refresh`: `trigger_is_held` bypasses its cache gate until then,
/// and `this_runs_ms` returns 0 (the same value as `edge_ago`'s never-stamped sentinel — see
/// `this_runs_ms`).
static TRIGGER_CLOCK_ORIGIN: OnceLock<Instant> = OnceLock::new();

/// UNIT: ms on `TRIGGER_CLOCK_ORIGIN` (`this_runs_ms`) of the last pin-chord main-key edge; 0 =
/// never stamped (`edge_ago`). `resync_pin_main_down` clears a latched bit the poll says is up only
/// once this edge is at least `A_LATCH_RESYNCS_AFTER_MS` old (`None` = never stamped counts as
/// quiet; see `pin_main_down_bits_to_resync`).
static PIN_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

/// UNIT: ms on `TRIGGER_CLOCK_ORIGIN` (`this_runs_ms`) of the last toggle-chord main-key edge
/// (stamped in `note_toggle_edge`); 0 = never stamped. `resync_toggle_main_down` clears a latched
/// bit the poll says is up only once this edge is at least `A_LATCH_RESYNCS_AFTER_MS` old (`None` =
/// never stamped counts as quiet).
static TOGGLE_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

/// Monotonic count of every keyboard edge this hook has seen: one per `WM_KEYDOWN`,
/// `WM_SYSKEYDOWN`, `WM_KEYUP` or `WM_SYSKEYUP` in any window, counted before the document branch
/// (`key_hook_proc`). Readers gate keyboard polls on it: `src/shell/explorer_hook/main_loop.rs`
/// (`KeyboardPollCache`, `FocusMovePollCache`) and `trigger_is_held` (`trigger_read_is_due`).
static KEYBOARD_EDGE_SEQ: AtomicU64 = AtomicU64::new(0);

/// Acquire load of `KEYBOARD_EDGE_SEQ`: the hook's keyboard edge count so far this run.
pub(crate) fn keyboard_edge_seq() -> u64 {
    KEYBOARD_EDGE_SEQ.load(Ordering::Acquire)
}

/// Cache of the last `trigger_is_held` read: the keyboard-edge seq it was taken at
/// (`TRIGGER_READ_SEQ`, `u64::MAX` = never read), `this_runs_ms` when taken (`TRIGGER_READ_AT_MS`),
/// and the answer (`TRIGGER_READ_DOWN`). `trigger_is_held` reuses it while `TRIGGER_CLOCK_ORIGIN` is
/// set and `trigger_read_is_due` is false; a due read (new keyboard edge or
/// `A_LATCH_RESYNCS_AFTER_MS` of quiet) asks `read_trigger_is_held` (latch and/or `GetAsyncKeyState`
/// poll). Between due reads the trigger question is atomic loads only; an idle desktop re-polls
/// every `A_LATCH_RESYNCS_AFTER_MS`.
static TRIGGER_READ_SEQ: AtomicU64 = AtomicU64::new(u64::MAX);
static TRIGGER_READ_AT_MS: AtomicU64 = AtomicU64::new(0);
static TRIGGER_READ_DOWN: AtomicBool = AtomicBool::new(false);

/// Quiet window, milliseconds (UNIT: ms).
/// `the_latch_still_stands` keeps a hook-seen edge standing while its age is below this even if the
/// poll says up; at or past it, a latched bit the poll says up is cleared
/// (`pin_main_down_bits_to_resync` for the pin/toggle latches, `read_trigger_is_held` for the
/// trigger latch). WHY: a key released while another program had the foreground, or a hook the OS
/// removed without saying so, leaves a bit standing with nothing holding it, and the key would hold
/// every later preview/press as a repeat for the rest of the run. Also the trigger read cache's
/// fallback resync interval (`trigger_read_is_due`).
const A_LATCH_RESYNCS_AFTER_MS: u64 = 200;

/// Re-exported from `crate::app::seam` because the preview loop reads them cross-process:
/// `PIN_MAIN_DOWN` is the `PIN_CHORDS` down latch (bit per slot; tells a press from a repeat) and
/// `TOGGLE_PRESSES` the preview shortcut's count. Pin-key presses are not re-exported: they are
/// counted per standing block (`Presses::InEveryViewer` -> `note_a_pin_press_at`), because what a
/// press means is each window's own (`crate::app::seam::PIN_PRESSES`).
pub(crate) use crate::app::seam::PIN_MAIN_DOWN;
pub(crate) use crate::app::seam::TOGGLE_PRESSES;

/// Bit per `TOGGLE_CHORDS` slot whose main key the hook last saw down; cleared by the key-up edge
/// (`note_key_edge` down=false) and by `resync_toggle_main_down`.
static TOGGLE_MAIN_DOWN: AtomicU32 = AtomicU32::new(0);

/// One keyboard edge of the preview shortcut against `TOGGLE_CHORDS`; true iff it counted a press.
///
/// CONTRACT: `vk` is not the main key of any `TOGGLE_CHORDS` slot -> false after one pass over the
/// table (no companion poll, no clock read: runs on every keystroke). Otherwise stamps
/// `TOGGLE_LAST_EDGE_MS` (down and up) and delegates to `note_key_edge` with
/// `Presses::Once(&TOGGLE_PRESSES)` and `count_press = || true`: a held key is one press.
/// WHY global: the switch the shortcut throws is the run's, so it is counted outside Explorer too
/// (a pin focused, the desktop, any other program) and inside a document window; the key is never
/// swallowed (`key_hook_proc` passes it on).
/// XREF: `resync_toggle_main_down` (`A_LATCH_RESYNCS_AFTER_MS` quiet gate).
fn note_toggle_edge(vk: i32, down: bool) -> bool {
    if main_slots_of(&TOGGLE_CHORDS, vk) == 0 {
        return false;
    }
    TOGGLE_LAST_EDGE_MS.store(this_runs_ms(), Ordering::Release);
    note_key_edge(
        &TOGGLE_CHORDS,
        &TOGGLE_MAIN_DOWN,
        Presses::Once(&TOGGLE_PRESSES),
        vk,
        down,
        || true,
    )
}

/// Clear chord latches and suppressed-key flags on a key-up delivered over a document window.
///
/// CONTRACT: called by `key_hook_proc`'s `a_documents_window` branch for every message; returns
/// unless `message` is `WM_KEYUP` or `WM_SYSKEYUP`. On key-up: stamps `PIN_LAST_EDGE_MS` if `vk`
/// is a `PIN_CHORDS` main key; clears `vk`'s `PIN_MAIN_DOWN` and `TOGGLE_MAIN_DOWN` bits via
/// `note_key_edge(..., down = false, ...)` (its `count_press` never runs); clears `vk`'s
/// `TRIGGER_MAIN_DOWN` bits via `note_trigger_edge`; clears `PIN_KEY_DOWN` and `PIN_RETURN_DOWN`
/// unconditionally. Counts nothing: releases never count (see `the_pin_answers_key`).
/// WHY: the document branch returns before the non-document bookkeeping (`PIN_MAIN_DOWN`'s key-up
/// clear in `key_hook_proc`, `note_trigger_edge`, `pin_toggle_held_after`), so a key latched before
/// the caret moved into the document — or a prioritized pin-key press the branch marked with
/// `pin_first_press` — would keep its bit down and the next press would read as a repeat.
fn let_the_document_have_the_key(vk: i32, message: u32) {
    if !matches!(message, WM_KEYUP | WM_SYSKEYUP) {
        return;
    }
    if pin_main_slots(vk) != 0 {
        note_pin_edge();
    }

    let nothing = || false;
    let _ = note_key_edge(
        &PIN_CHORDS,
        &PIN_MAIN_DOWN,
        Presses::InEveryViewer {
            point: (0, 0),
            explorer_fg: false,
        },
        vk,
        false,
        nothing,
    );
    let _ = note_key_edge(
        &TOGGLE_CHORDS,
        &TOGGLE_MAIN_DOWN,
        Presses::Once(&TOGGLE_PRESSES),
        vk,
        false,
        nothing,
    );
    note_trigger_edge(&TRIGGER_CHORDS, &TRIGGER_MAIN_DOWN, vk, false);

    // Also clear the two suppressed-key flags (`PIN_KEY_DOWN` for TogglePlayback, `PIN_RETURN_DOWN`
    // for PlayRow): the document branch never calls `pin_toggle_held_after` (see its doc).
    PIN_KEY_DOWN.store(false, Ordering::Release);
    PIN_RETURN_DOWN.store(false, Ordering::Release);
}

/// Re-exported from `crate::app::seam`: `pin_key_command(vk)` -> `PIN_KEY_COMMANDS` command index
/// (`key_hook_proc`), and `pin_key_message_acts(message)` -> true only for plain `WM_KEYDOWN`
/// (`the_pin_answers_key`, shared with `src/ui/preview_window/window_proc.rs::pinned_key_message_command`).
/// The table's keys and order must match the pin window's `pinned_key_command` and
/// `hook_pin_key_command`: a key in one and not the other is acted on and passed on (double
/// action). Guard: `src/ui/preview_window/tests/pin_input.rs::
/// the_hook_and_the_pin_window_answer_the_same_keys_the_same_way`.
pub(crate) use crate::app::seam::{pin_key_command, pin_key_message_acts};
#[cfg(test)]
use crate::app::seam::{PIN_COMMAND_COUNT, PIN_KEY_COMMANDS};

/// Command index of `PinCommand::TogglePlayback` (`PIN_KEY_COMMANDS` row 3, `Space`); one of two
/// rows whose repeats are not commands (the other is `PIN_COMMAND_PLAY_ROW`, `Return`).
/// WHY: a held Space would flicker play/pause at Windows' repeat rate, while a held arrow walks the
/// folder and a held `T` steps the subtitle track. The pin's own window keeps the same rule
/// (`src/ui/preview_window/window_proc.rs::pinned_key_down_command`).
/// XREF: `PIN_KEY_DOWN`, `pin_key_press_is_a_command`.
const PIN_COMMAND_TOGGLE_PLAYBACK: usize = 3;

/// Command index of `PinCommand::PlayRow` (`PIN_KEY_COMMANDS` row 12, `Return`), the second of the
/// two rows whose repeats are not commands (see `PIN_COMMAND_TOGGLE_PLAYBACK`).
/// WHY: a held `Return` would play the picked row at the repeat rate, and with no pick in the band
/// it is the open key (`pin_open_key`, plain `Return` by default): a held one would hand the file
/// over again and again, in a detached window that stays up without limit. The pin's own window
/// answers its repeats the same way (`pinned_key_down_command`).
/// XREF: `PIN_RETURN_DOWN`.
const PIN_COMMAND_PLAY_ROW: usize = 12;

/// Held state of the two repeat-suppressed commands: `PIN_KEY_DOWN` for
/// `PIN_COMMAND_TOGGLE_PLAYBACK` (`Space`), `PIN_RETURN_DOWN` for `PIN_COMMAND_PLAY_ROW` (`Return`).
/// Read/written by `key_hook_proc` through `pin_suppressed_down_flag` and `pin_toggle_held_after`;
/// cleared on a document key-up by `let_the_document_have_the_key`. One flag per suppressed key:
/// every other `PIN_KEY_COMMANDS` row's repeats are commands, so a flag per row would read nothing.
static PIN_KEY_DOWN: AtomicBool = AtomicBool::new(false);
static PIN_RETURN_DOWN: AtomicBool = AtomicBool::new(false);

/// CONTRACT: `PIN_COMMAND_TOGGLE_PLAYBACK` -> `PIN_KEY_DOWN`; `PIN_COMMAND_PLAY_ROW` ->
/// `PIN_RETURN_DOWN`; any other command -> `None` (its repeats are commands).
fn pin_suppressed_down_flag(command: u8) -> Option<&'static AtomicBool> {
    if command as usize == PIN_COMMAND_TOGGLE_PLAYBACK {
        Some(&PIN_KEY_DOWN)
    } else if command as usize == PIN_COMMAND_PLAY_ROW {
        Some(&PIN_RETURN_DOWN)
    } else {
        None
    }
}

/// Whether a press in a document window is the pin's rather than the page's:
/// `prioritize_shortcuts && pin_is_up && bound_as_a_pin_key` (`Prioritize Shortcuts` on, a pin
/// standing, `vk` a `PIN_CHORDS` main key).
/// WHY: `key_hook_proc`'s document branch otherwise stands down for `a_documents_window` and lets
/// the page keep its keys (including Space for scrolling); `Prioritize Shortcuts` reclaims only
/// the pin key (`key_hook_proc`).
fn pin_shortcut_is_the_pins_in_a_document(
    prioritize_shortcuts: bool,
    pin_is_up: bool,
    bound_as_a_pin_key: bool,
) -> bool {
    prioritize_shortcuts && pin_is_up && bound_as_a_pin_key
}

/// Whether a `WM_KEYDOWN` of `command` is a command, given its suppressed-key flag's previous value
/// `was_down` (see `pin_suppressed_down_flag`).
/// CONTRACT: `true` unless `command` is one of the two repeat-suppressed rows and `was_down` is
/// true. Only `PIN_COMMAND_TOGGLE_PLAYBACK` (`Space`) and `PIN_COMMAND_PLAY_ROW` (`Return`) turn a
/// repeat into no command; a held arrow walks the folder and a held `T` steps the subtitle track
/// (the pin's own rule: `src/ui/preview_window/window_proc.rs::pinned_key_down_command`).
/// WHY per-key flags: `was_down` is that suppressed key's own flag, or another key's press could
/// clear it out from under a Space still down.
fn pin_key_press_is_a_command(command: u8, was_down: bool) -> bool {
    pin_suppressed_down_flag(command).is_none() || !was_down
}

/// What a Win chord makes of one of the pin's four arrows while the caret is in one of the pin's
/// two windows (`pin_owns_caret`).
///
/// Win chords belong to the Shell and this pin, never to the pin key table (`key_hook_proc`):
/// `Win`+Down = `Minimize`, `Win`+Shift+Left/Right = `MoveLeft`/`MoveRight`, every other Win+arrow =
/// `Swallowed` (counted by nothing). WHY MoveLeft/MoveRight are this app's own move: the pin window
/// is placed from the box the pin remembers, so a Shell move would be undone on the next placement
/// (`src/ui/preview_window/pin_geometry.rs::carried_pin_box`); a `Win`+Up left to the Shell would
/// maximize a window whose box the pin owns.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum PinWinChord {
    /// `Win`+Down (Shift not held): the pin's own minimize, into the place `Pin Mode → Minimize to`
    /// names (`collapse_pin` -> `pin_minimize_to`; `PinCommand::Minimize`).
    Minimize,
    /// `Win`+Shift+Left: the window carried whole to the display left of its own, same size and
    /// relative position (`PinCommand::MoveToDisplay(PinSide::Left)`, `carried_pin_box`).
    MoveLeft,
    /// `Win`+Shift+Right: the same, to the display on the right.
    MoveRight,
    /// Swallowed and counted by nothing: `Win`+Up, `Win`+Left/Right without Shift, and
    /// `Win`+Shift+Up/Down — Shell box arrangements a pin has no answer to.
    Swallowed,
}

impl PinWinChord {
    /// Counter index in `crate::app::seam::PIN_WIN_CHORDS` (`PIN_WIN_CHORD_COUNT`: 0 minimize,
    /// 1 move left, 2 move right; `src/ui/preview_window/window_proc.rs::hook_pin_win_chord`
    /// decodes the same indices), or `None` for `Swallowed` (nothing for the loop to act on).
    fn counted(self) -> Option<u8> {
        match self {
            Self::Minimize => Some(0),
            Self::MoveLeft => Some(1),
            Self::MoveRight => Some(2),
            Self::Swallowed => None,
        }
    }
}

/// What a Win chord makes of `vk`, from whether Win and Shift are held with it: only the four
/// arrows (`VK_LEFT`..`VK_DOWN`, 0x25..=0x28) are chords; `None` without `win_down`. Any other key
/// under Win is the Shell's and not this app's: `Win`+Space is the keyboard layout's, `Win`+T the
/// taskbar's, `Win`+Esc the magnifier's.
fn pin_win_chord(vk: i32, win_down: bool, shift_down: bool) -> Option<PinWinChord> {
    const VK_LEFT_CODE: i32 = 0x25;
    const VK_UP_CODE: i32 = 0x26;
    const VK_RIGHT_CODE: i32 = 0x27;
    const VK_DOWN_CODE: i32 = 0x28;

    if !win_down || !matches!(vk, VK_LEFT_CODE | VK_UP_CODE | VK_RIGHT_CODE | VK_DOWN_CODE) {
        return None;
    }

    Some(match (vk, shift_down) {
        (VK_DOWN_CODE, false) => PinWinChord::Minimize,
        (VK_LEFT_CODE, true) => PinWinChord::MoveLeft,
        (VK_RIGHT_CODE, true) => PinWinChord::MoveRight,
        // `Win`+Up maximizes, `Win`+Left/Right (no Shift) snaps, and `Win`+Shift+Up/Down stretches or
        // restores the height: Shell box arrangements of a box the pin owns, none a folder walk.
        _ => PinWinChord::Swallowed,
    })
}

/// Whether a Win chord takes `vk` away from the pin's own window too, given whether Win is held:
/// true for the same four arrows `pin_win_chord` names, whichever way Shift is held.
/// Callers: `src/ui/preview_window/window_proc.rs::pinned_key_message_command` and the open-key
/// guard; a Win chord that reaches the pin window is answered with nothing (the hook normally
/// swallows it while the caret is in the pin's window — `key_hook_proc` checks Win chords before
/// the key table and the field gate).
pub(crate) fn a_win_chord_takes(vk: i32, win_down: bool) -> bool {
    pin_win_chord(vk, win_down, false).is_some()
}

/// What the hook does with one message about a key of `PIN_KEY_COMMANDS`, once the caret is known
/// to be in one of the pin's two windows (`pin_owns_caret`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum PinKeyAnswer {
    /// Let through to the window the caret is in, counting nothing.
    PassedOn,
    /// Swallowed, and counted as one press of this command.
    Command(u8),
    /// Swallowed and counted by nothing: `WM_SYSKEYDOWN`, a release, or a repeat of a suppressed
    /// command.
    Swallowed,
}

/// What the hook does with one message about a pin-table key (`command` from `pin_key_command`),
/// pure so `key_hook_proc` is the only place the answer is acted on.
///
/// CONTRACT:
/// - `field_up`: `PassedOn` for every message/key — the text field's characters are the `WM_CHAR`
///   `TranslateMessage` makes after the hook, so a swallowed `Space`/`T` would never reach the
///   query (`PIN_FIND_BAR_UP`, `PIN_PLAYLIST_SEARCH_UP`).
/// - `WM_KEYDOWN` (`pin_key_message_acts`): `Command(command)` iff
///   `pin_key_press_is_a_command(command, toggle_was_down)`, else `Swallowed` (repeat of a
///   suppressed key).
/// - `WM_SYSKEYDOWN`, `WM_KEYUP`, `WM_SYSKEYUP`: `Swallowed` (system chord or release; counted by
///   nothing — the pin's own window throws them away too).
/// - any other message: `PassedOn`.
///
/// `toggle_was_down` is the pre-update held state of the command's suppressed flag (read only for
/// the two repeat-suppressed commands). `field_up` is either text field: the find bar over a pinned
/// page or the playlist band's search.
fn the_pin_answers_key(
    command: u8,
    message: u32,
    field_up: bool,
    toggle_was_down: bool,
) -> PinKeyAnswer {
    if field_up {
        return PinKeyAnswer::PassedOn;
    }

    if pin_key_message_acts(message) {
        return if pin_key_press_is_a_command(command, toggle_was_down) {
            PinKeyAnswer::Command(command)
        } else {
            PinKeyAnswer::Swallowed
        };
    }

    if matches!(message, WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
        return PinKeyAnswer::Swallowed;
    }

    PinKeyAnswer::PassedOn
}

/// Next value of a suppressed command's held flag (`PIN_KEY_DOWN` / `PIN_RETURN_DOWN`) after one
/// message about `command`, given its previous value `toggle_was_down`.
///
/// CONTRACT: non-suppressed `command` (`pin_suppressed_down_flag` = `None`) -> `toggle_was_down`.
/// Suppressed command: `!owns_caret` -> `false`; `owns_caret` + `WM_KEYDOWN` -> `true`;
/// `owns_caret` + `WM_KEYUP` -> `false`; `owns_caret` + anything else (`WM_SYSKEYDOWN`/
/// `WM_SYSKEYUP`) -> `toggle_was_down`.
/// WHY `!owns_caret -> false`: the global hook still sees the release, but the caret is another
/// window's, so a flag left standing would make the next Space/`Return` over the pin look like a
/// held key's repeat and be swallowed until the key was pressed and released over the pin again.
/// The cost is at most one press answered wrong when the caret is taken away with the key still
/// held.
/// XREF: `key_hook_proc` (passes the pre-update `toggle_was_down` to `the_pin_answers_key`),
/// `let_the_document_have_the_key` (clears both flags on a key-up over a document window).
fn pin_toggle_held_after(
    command: u8,
    message: u32,
    owns_caret: bool,
    toggle_was_down: bool,
) -> bool {
    // The flag is a suppressed key's own (see `pin_key_press_is_a_command`): a message about any
    // other pin-table key leaves it unchanged. `PIN_RETURN_DOWN` (`PlayRow`, `Return`) is the twin,
    // answered the same way.
    if pin_suppressed_down_flag(command).is_none() {
        return toggle_was_down;
    }

    if !owns_caret {
        return false;
    }

    // Only plain key-down sets and plain key-up clears; `WM_SYSKEYDOWN`/`WM_SYSKEYUP` (e.g.
    // Alt+Space) leave the flag unchanged — `pin_key_message_acts` is plain `WM_KEYDOWN` only, so
    // `the_pin_answers_key` swallows the chord without consulting the flag.
    match message {
        WM_KEYDOWN => true,
        WM_KEYUP => false,
        _ => toggle_was_down,
    }
}

/// Whether the foreground window is one of this pin's two windows: `owner` (the pin's own window)
/// or `video` (the pin's published player window).
///
/// CONTRACT: `owner != 0 && foreground != 0 && (foreground == owner || (video != 0 && foreground ==
/// video))`. Same match rule as `crate::app::seam::the_pin_of_the_window` (keyboard hook) and the
/// core of `pin_owns_foreground` (wheel hook).
/// INVARIANT: one owner per press. When true the hook swallows pin-table keys
/// (`the_pin_answers_key`), so the pin window's own key handling
/// (`src/ui/preview_window/window_proc.rs::pinned_key_message_command`) is shadowed for them while
/// no text field is up (`field_up` passes them on). When false the key goes to the foreground
/// window (not a global remap) and no pin-table command is counted; only a pin-key main key still
/// counts as a pin press (`should_count_pin_press`). The loop drains the counters this hook fills
/// (`crate::app::seam::take_pin_key_presses`) and never re-counts a press, so no tick answers the
/// same press twice.
/// GOTCHA: `owner == 0` means no pin, and a just-closed pin leaves its handles published for a
/// tick, so owner 0 must own nothing. `video` alone cannot own either: a retired player keeps its
/// handle while its replacement takes the picture over
/// (`src/ui/preview_window/video_retire.rs::retire_replaced_player`), and keys must not be taken
/// from a stale FFmpeg window.
fn pin_owns_caret(owner: u64, video: u64, foreground: u64) -> bool {
    owner != 0 && foreground != 0 && (foreground == owner || (video != 0 && foreground == video))
}

/// `pin_owns_caret` asked of `block`'s published handles: whether `block`'s pin owns the foreground
/// now, or no pin is up at all.
///
/// CONTRACT: `owner == 0` -> true (no pin: a hover preview is under the pointer, nothing of anybody
/// else's to take a key or notch from); `the_pin_stands_over_everything(block)` -> true; else
/// `GetForegroundWindow()` -> `pin_owns_caret(owner, video, foreground)`. A pin with
/// `Pin Mode → Always on Top` off can sit behind another program, and while the user is in that
/// program its keys/notches are that program's.
/// WHY here: called from `src/shell/wheel_input.rs::preview_takes_the_wheel` inside a `WH_MOUSE_LL`
/// callback, which may not lock or walk the desktop; reads published atomics and one
/// `GetForegroundWindow`. The keyboard hook asks the same rule per key through
/// `crate::app::seam::the_pin_of_the_window`.
/// It is asked of one block because it is asked once a box: the caller has already found the block
/// whose published box holds the notch (`crate::app::seam::PublishedRegion::the_block_over`), and
/// the notch belongs to that window's pin.
pub(crate) fn pin_owns_foreground(block: &'static crate::app::seam::ViewerFacts) -> bool {
    let (owner, video) = crate::app::seam::the_windows_of_the_pin(block);
    if owner == 0 {
        return true;
    }

    // A topmost pin is the window on screen wherever the keyboard is, so a notch in its published
    // box is the pin's own (`Pin Mode → Always on Top`). Without this the wheel ignored a hovered
    // topmost pin until it was clicked.
    if crate::app::seam::the_pin_stands_over_everything(block) {
        return true;
    }

    // SAFETY: `GetForegroundWindow` is a Win32 query with no preconditions; it returns NULL when no
    // window has focus (0 -> `pin_owns_caret` false).
    let foreground = unsafe { GetForegroundWindow().0 as u64 };
    pin_owns_caret(owner, video, foreground)
}

/// The `WH_KEYBOARD_LL` hook thread and its message pump; `request_stop` posts `WM_QUIT` to it and
/// `main` joins the handle. XREF: `src/shell/hook_thread.rs::HookThread`.
static KEY_THREAD: super::hook_thread::HookThread = super::hook_thread::HookThread::new();

/// Virtual key for a configured keyboard key name, or `None` if the name is not one this app reads.
///
/// CONTRACT: trims and ASCII-lowercases; accepts the named keys in `spelled_key_to_vk`, one ASCII
/// letter or digit, and `f1`..=`f24` (0x70..=0x87). Underscores are stripped, so `page_down` and
/// `pagedown` are the same name. Left/right modifier variants (`lalt`/`ralt`, `lctrl`/`rctrl`,
/// `lshift`/`rshift`) are separate names/VKs. Mouse names (`mouse3`..`mouse5`) are matched in
/// `src/shell/key_binding.rs::parse_key` before it delegates here.
pub(crate) fn key_to_vk(key: &str) -> Option<i32> {
    let key = key.trim().to_ascii_lowercase();
    // Underscores are ignored: `page_down` and `pagedown` are the same name.
    spelled_key_to_vk(&key).or_else(|| {
        key.contains('_')
            .then(|| spelled_key_to_vk(&key.replace('_', "")))
            .flatten()
    })
}

fn spelled_key_to_vk(key: &str) -> Option<i32> {
    let vk = match key {
        "alt" | "menu" => 0x12,
        "shift" => 0x10,
        "ctrl" | "control" => 0x11,
        "win" | "windows" | "meta" => 0x5B,
        "space" => 0x20,
        "tab" => 0x09,
        "enter" | "return" => 0x0D,
        "esc" | "escape" => 0x1B,
        "backspace" => 0x08,
        "capslock" | "caps_lock" => 0x14,
        "left" => 0x25,
        "up" => 0x26,
        "right" => 0x27,
        "down" => 0x28,
        "insert" | "ins" => 0x2D,
        "delete" | "del" => 0x2E,
        "home" => 0x24,
        "end" => 0x23,
        "pageup" | "pgup" => 0x21,
        "pagedown" | "pgdn" => 0x22,
        "lshift" | "leftshift" => 0xA0,
        "rshift" | "rightshift" => 0xA1,
        "lctrl" | "leftctrl" | "lcontrol" | "leftcontrol" => 0xA2,
        "rctrl" | "rightctrl" | "rcontrol" | "rightcontrol" => 0xA3,
        "lalt" | "leftalt" => 0xA4,
        "ralt" | "rightalt" => 0xA5,
        key if key.len() == 1 => {
            let byte = key.as_bytes()[0];
            if byte.is_ascii_alphabetic() {
                byte.to_ascii_uppercase() as i32
            } else if byte.is_ascii_digit() {
                byte as i32
            } else {
                return None;
            }
        }
        key if key.starts_with('f') => {
            let n = key[1..].parse::<i32>().ok()?;
            if (1..=24).contains(&n) {
                0x70 + (n - 1)
            } else {
                return None;
            }
        }
        _ => return None,
    };

    Some(vk)
}

/// Bind this process's chord tables and `PIN_SHORTCUTS_PRIORITIZE` from `CONFIG`.
///
/// CONTRACT: pin chords when `config.pin_gate_allows()`, else all-zero; toggle chords always
/// (`config.toggle_key`); trigger chords when `config.trigger_key_enabled`, else all-zero. An empty
/// or unparseable setting falls back to its built-in default with a stderr line
/// (`crate::shell::key_binding::parse_or_default_saying`), never to unbound. Also starts
/// `TRIGGER_CLOCK_ORIGIN` and resets `TRIGGER_READ_SEQ` (`u64::MAX`, invalidates the cached trigger
/// read). Callers: tray and viewer startup (before each spawns its hook), the config watcher after
/// a manual edit (`src/main.rs::watch_the_configuration`), tray menu writes
/// (`src/shell/tray/commands/setters.rs`, `toggles.rs`), and the preview loop on a config
/// generation change or `PreviewMessage::ConfigChanged`
/// (`src/ui/preview_window/event_loop.rs`). Hook paths read only the atomics set here, never
/// `CONFIG` (a low-level hook may not take a lock).
pub(crate) fn refresh() {
    // A poisoned `CONFIG` lock is another thread's panic, not a missing configuration: recover with
    // `into_inner` (the recovery `src/config/mod.rs::snapshot`/`commit_config` and `main.rs` use)
    // so the chords stay bound to what the file says; refusing the lock would unbind every chord
    // and read the toggle key as dead until the next `refresh`.
    let (wanted, toggle_wanted, trigger_wanted) = {
        let config = CONFIG
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let pin = if config.pin_gate_allows() {
            let binding = crate::shell::key_binding::parse_or_default_saying(
                &config.pin_key,
                crate::shell::key_binding::DEFAULT_PIN_KEY,
                "pin_key",
            );
            crate::shell::key_binding::packed_binding(&binding)
        } else {
            [0; crate::shell::key_binding::MAX_ALTERNATIVES]
        };
        let toggle = crate::shell::key_binding::parse_or_default_saying(
            &config.toggle_key,
            crate::config::config::DEFAULT_TOGGLE_KEY,
            "toggle_key",
        );
        // A trigger key switched off binds nothing, exactly as the pin key does when its feature is
        // off; the tick's own `trigger_key_enabled` check asks the setting again before it calls
        // `trigger_is_held` (`src/shell/explorer_hook/main_loop.rs`).
        let trigger = if config.trigger_key_enabled {
            let binding = crate::shell::key_binding::parse_or_default_saying(
                &config.trigger_key,
                crate::shell::key_binding::DEFAULT_TRIGGER_KEY,
                "trigger_key",
            );
            crate::shell::key_binding::packed_binding(&binding)
        } else {
            [0; crate::shell::key_binding::MAX_ALTERNATIVES]
        };
        PIN_SHORTCUTS_PRIORITIZE.store(config.pin_shortcuts_prioritize, Ordering::Release);
        (
            pin,
            crate::shell::key_binding::packed_binding(&toggle),
            trigger,
        )
    };

    TRIGGER_CLOCK_ORIGIN.get_or_init(Instant::now);
    TRIGGER_READ_SEQ.store(u64::MAX, Ordering::Release);
    install_chords(&PIN_CHORDS, &PIN_MAIN_DOWN, wanted);
    install_chords(&TOGGLE_CHORDS, &TOGGLE_MAIN_DOWN, toggle_wanted);
    install_chords(&TRIGGER_CHORDS, &TRIGGER_MAIN_DOWN, trigger_wanted);
}

/// Put a packed binding table into the hook's atomics (`chords`) and clear `main_down` if any slot
/// changed. WHY: a key changed under a held key never sees the old key's release once the watch has
/// moved, and a press counted for it would be a press with no finger behind it.
fn install_chords(
    chords: &[AtomicU64],
    main_down: &AtomicU32,
    wanted: [u64; crate::shell::key_binding::MAX_ALTERNATIVES],
) {
    let mut changed = false;
    for (slot, packed) in chords.iter().zip(wanted) {
        if slot.swap(packed, Ordering::AcqRel) != packed {
            changed = true;
        }
    }
    if changed {
        main_down.store(0, Ordering::Release);
    }
}

/// Where one counted press of a chord lands. `Once`: the preview shortcut's run-wide count
/// (`TOGGLE_PRESSES`), because a count in every block would let each standing preview loop flip
/// the setting once (`crate::app::seam::TOGGLE_PRESSES`). `InEveryViewer`: the pin key's press,
/// counted in every standing block because what a press means is each window's own (a hover raises
/// a pin, the bubble brings it back; `crate::app::seam::PIN_PRESSES`).
#[derive(Clone, Copy)]
enum Presses<'a> {
    Once(&'a AtomicU32),
    /// A pin-key press counted in every standing block (`note_a_pin_press_at`), carrying the
    /// hook's press-time snapshot: the cursor `point` and whether a supported listing was in front.
    InEveryViewer {
        point: (i32, i32),
        explorer_fg: bool,
    },
}

impl Presses<'_> {
    fn count(self) {
        match self {
            Self::Once(cell) => {
                cell.fetch_add(1, Ordering::AcqRel);
            }
            Self::InEveryViewer { point, explorer_fg } => {
                crate::app::seam::note_a_pin_press_at(point, explorer_fg)
            }
        }
    }
}

/// Whether any `PIN_CHORDS` slot is non-zero in this process: the table the hooks read, not
/// `CONFIG`. Logged by the viewer's seam trace (`RHP_SEAM_TRACE`, `src/main.rs`). A process that
/// never ran `refresh` binds nothing and its mouse hook counts no press of a mouse pin button
/// (`note_mouse_button` -> `note_key_edge` finds no slots; see `refresh` and
/// `src/shell/wheel_input.rs::spawn_wheel_watcher`).
pub(crate) fn pin_key_is_bound() -> bool {
    PIN_CHORDS
        .iter()
        .any(|slot| slot.load(Ordering::Acquire) != 0)
}

/// Count a mouse pin button's edge the way the keyboard hook counts a key's.
///
/// Called from `src/shell/wheel_input.rs::wheel_hook_proc` for middle/extra button edges outside
/// the document-window gate, so it must stay hook-callback safe: atomics, `note_a_pin_press_at`
/// (snapshot + per-block counts + seam wake events) and `wake_preview_loop` only — no lock, no
/// desktop walk. `point` is the press the mouse hook saw; `foreground_is_listing` is whether a
/// supported listing was in front then (`explorer_fg` in `note_a_pin_press_at`).
pub(crate) fn note_mouse_button(
    vk: i32,
    down: bool,
    point: (i32, i32),
    foreground_is_listing: bool,
) {
    if note_key_edge(
        &PIN_CHORDS,
        &PIN_MAIN_DOWN,
        Presses::InEveryViewer {
            point,
            explorer_fg: foreground_is_listing,
        },
        vk,
        down,
        || true,
    ) {
        crate::app::seam::wake_preview_loop();
    }
}

/// Count a mouse toggle button's edge the way the keyboard hook counts a key's.
///
/// Called from `src/shell/wheel_input.rs::wheel_hook_proc` for each middle and extra button edge,
/// outside the document-window and pin gates the pin key's mouse half sits behind: the preview
/// shortcut is global, counted wherever pressed (a document window included) and never swallowed.
/// GOTCHA: the caller skips it when `detach::is_detached()` — the serving viewer's hook counts the
/// same edge, so counting there too would double it.
/// A button no toggle chord names costs one pass over `TOGGLE_CHORDS` and nothing else: no
/// companion poll, no clock read, no desktop call (`note_toggle_edge` fast path).
pub(crate) fn note_toggle_mouse_button(vk: i32, down: bool) {
    if note_toggle_edge(vk, down) {
        crate::app::seam::wake_preview_loop();
    }
}

/// Record a main key's down or up edge against a chord table; true iff this edge counted a press.
///
/// CONTRACT: false for an unbound `vk`, an up edge, a repeat (any slot for `vk` is already down),
/// no chord whose companions are held (`packed_press_matches`), or a false `count_press`;
/// duplicate alternatives for one main key share the latch and count at most one press.
/// INVARIANT: a down edge marks every slot for `vk` down in `main_down` even when companions are
/// unheld or the gate refuses, so a later repeat cannot become a first press (`key_hook_proc`,
/// `PIN_MAIN_DOWN`).
/// WHY: the count is gated by the caller through `count_press` rather than filtered after;
/// production down-edge callers pass `|| true` (`note_toggle_edge`, `note_mouse_button`), up-edge
/// callers `|| false` (`let_the_document_have_the_key`).
/// XREF: `Presses`, `crate::app::seam::PIN_MAIN_DOWN`.
fn note_key_edge(
    chords: &[AtomicU64],
    main_down: &AtomicU32,
    presses: Presses<'_>,
    vk: i32,
    down: bool,
    count_press: impl FnOnce() -> bool,
) -> bool {
    let slots = chords.iter().enumerate().fold(0, |slots, (index, slot)| {
        let packed = slot.load(Ordering::Acquire);
        if packed != 0 && crate::shell::key_binding::packed_main(packed) == vk {
            slots | (1u32 << index)
        } else {
            slots
        }
    });
    if slots == 0 {
        return false;
    }

    if !down {
        main_down.fetch_and(!slots, Ordering::AcqRel);
        return false;
    }

    // INVARIANT: all slots for `vk` are marked down before the companion/gate checks, so an
    // out-of-order or refused press cannot turn a later repeat into a first press (see
    // `key_hook_proc`).
    let first = main_down.fetch_or(slots, Ordering::AcqRel) & slots == 0;
    let matched = chords.iter().enumerate().any(|(index, slot)| {
        slots & (1u32 << index) != 0
            && crate::shell::key_binding::packed_press_matches(slot.load(Ordering::Acquire), vk)
    });
    if first && matched && count_press() {
        presses.count();
        return true;
    }
    false
}

/// Bit per `PIN_CHORDS` slot whose main key is `vk` (see `main_slots_of`).
fn pin_main_slots(vk: i32) -> u32 {
    main_slots_of(&PIN_CHORDS, vk)
}

/// Bit per slot of any packed chord table whose main key is `vk`; loads atomics only so hook
/// callbacks take no lock.
fn main_slots_of(chords: &[AtomicU64], vk: i32) -> u32 {
    chords.iter().enumerate().fold(0, |slots, (index, slot)| {
        let packed = slot.load(Ordering::Acquire);
        if packed != 0 && crate::shell::key_binding::packed_main(packed) == vk {
            slots | (1u32 << index)
        } else {
            slots
        }
    })
}

/// Whether any non-zero slot of `chords` has `vk` as its main key.
fn chords_bind_main(chords: &[AtomicU64], vk: i32) -> bool {
    chords.iter().any(|slot| {
        let packed = slot.load(Ordering::Acquire);
        packed != 0 && crate::shell::key_binding::packed_main(packed) == vk
    })
}

/// Whether `vk` is the main key of a bound `PIN_CHORDS` slot right now.
///
/// WHY: the explorer hook's pick road (`src/shell/explorer_hook/input.rs::mouse_buttons`) asks
/// this table rather than `CONFIG`, which a hook callback may not lock; the mouse press that takes
/// a pin up is the pin key, not a click in the listing under it.
/// XREF: `src/shell/explorer_hook/input.rs::a_press_is_a_pick_button`,
/// `src/shell/wheel_input.rs::wheel_hook_proc`.
pub(crate) fn a_mouse_button_is_the_pin_key(vk: i32) -> bool {
    chords_bind_main(&PIN_CHORDS, vk)
}

/// Whether `vk` is a navigation/type-ahead key over a listing.
/// UNIT: VK ranges `0x21..=0x28` (VK_PRIOR, VK_NEXT, VK_END, VK_HOME, the four arrows),
/// `0x30..=0x39` (number row), `0x60..=0x69` (numpad), `0x41..=0x5A` (letters).
fn is_navigation_or_typeahead_virtual_key(vk: i32) -> bool {
    // `0x21..=0x28` are VK_PRIOR, VK_NEXT, VK_END, VK_HOME and the four arrows.
    matches!(vk, 0x21..=0x28 | 0x30..=0x39 | 0x60..=0x69 | 0x41..=0x5A)
}

/// Whether `vk` is navigation/type-ahead with neither `Ctrl` nor `Alt` held (either makes it a
/// chord).
fn is_navigation_or_typeahead_key(vk: i32, ctrl_down: bool, alt_down: bool) -> bool {
    is_navigation_or_typeahead_virtual_key(vk) && !ctrl_down && !alt_down
}

/// Pure: true iff any slot bit in `down` names a non-zero chord whose companions are held per
/// `is_down` (the main key is the caller's latch, not re-read here).
fn latch_holds_a_trigger_chord_with(
    chords: &[AtomicU64],
    down: u32,
    is_down: impl Fn(i32) -> bool,
) -> bool {
    chords.iter().enumerate().any(|(index, slot)| {
        if down & (1u32 << index) == 0 {
            return false;
        }
        let packed = slot.load(Ordering::Acquire);
        packed != 0 && crate::shell::key_binding::packed_companions_held_with(packed, &is_down)
    })
}

/// Hook-side half of `trigger_is_held`: any `TRIGGER_CHORDS` slot latched in `TRIGGER_MAIN_DOWN`
/// whose companions are held now.
fn the_latch_holds_a_trigger_key() -> bool {
    latch_holds_a_trigger_chord_with(
        &TRIGGER_CHORDS,
        TRIGGER_MAIN_DOWN.load(Ordering::Acquire),
        crate::shell::key_binding::key_is_down,
    )
}

/// Poll-side half of `trigger_is_held`: any `TRIGGER_CHORDS` slot whose main key and companions
/// are all down now (`packed_held`).
fn trigger_poll_is_down() -> bool {
    TRIGGER_CHORDS
        .iter()
        .any(|slot| crate::shell::key_binding::packed_held(slot.load(Ordering::Acquire)))
}

/// Latch a trigger chord main-key edge in `main_down`, stamp `TRIGGER_LAST_EDGE_MS`, wake the
/// Explorer hook loop.
///
/// CONTRACT: no count, no swallow, no lock, no desktop walk (atomics, `this_runs_ms` and
/// `wake_tray` only); the key still reaches the window. A release clears the bit at once;
/// `trigger_is_held` ORs this latch with its poll for edges the hook is never given.
/// XREF: `crate::app::seam::wake_tray`, `the_hook_saw_an_edge_ago`.
fn note_trigger_edge(chords: &[AtomicU64], main_down: &AtomicU32, vk: i32, down: bool) {
    let slots = main_slots_of(chords, vk);
    if slots == 0 {
        return;
    }

    if down {
        main_down.fetch_or(slots, Ordering::AcqRel);
    } else {
        main_down.fetch_and(!slots, Ordering::AcqRel);
    }
    // Stamp both press and release: the age is what tells the read whether this hook is still
    // being given trigger edges at all.
    TRIGGER_LAST_EDGE_MS.store(this_runs_ms(), Ordering::Release);
    // GOTCHA: releasing the trigger must wake the Explorer hook's held-back wait (`wake_tray`)
    // at once, or a held-back preview stays held for `held_back_sleep_ms`
    // (`src/shell/explorer_hook/main_loop.rs`, 500-1000 ms) after the hand leaves the key.
    crate::app::seam::wake_tray();
}

/// This run's ms since `TRIGGER_CLOCK_ORIGIN` (`refresh` starts it; 0 before init and during the
/// first millisecond, which is `edge_ago`'s "never stamped" sentinel — see `edge_ago`).
fn this_runs_ms() -> u64 {
    TRIGGER_CLOCK_ORIGIN
        .get()
        .map_or(0, |origin| origin.elapsed().as_millis() as u64)
}

/// ms since the hook last saw a trigger chord edge, or `None` if never stamped (see `edge_ago`).
fn the_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&TRIGGER_LAST_EDGE_MS, now_ms)
}

/// ms since the hook last saw a pin chord edge, or `None` if never stamped (see `edge_ago`).
fn the_pin_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&PIN_LAST_EDGE_MS, now_ms)
}

/// ms since the hook last saw a toggle chord edge, or `None` if never stamped (see `edge_ago`).
fn the_toggle_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&TOGGLE_LAST_EDGE_MS, now_ms)
}

/// ms since `stamp` was last written, or `None` when it is 0 ("never stamped"; also 0 during the
/// run's first ms — see `this_runs_ms`).
fn edge_ago(stamp: &AtomicU64, now_ms: u64) -> Option<u64> {
    match stamp.load(Ordering::Acquire) {
        0 => None,
        seen_at => Some(now_ms.saturating_sub(seen_at)),
    }
}

/// Stamp `PIN_LAST_EDGE_MS` with `this_runs_ms` (same clock as the trigger edge).
fn note_pin_edge() {
    PIN_LAST_EDGE_MS.store(this_runs_ms(), Ordering::Release);
}

/// Pure: bitmask of latched pin slots (`down`) to clear because the hook is quiet and the poll
/// says the key is up.
///
/// CONTRACT: for each set bit whose `packed` is non-zero: kept when `packed_main` is 0,
/// `is_down(main)` is true, or `the_latch_still_stands(seen_ago_ms, false)` holds (edge younger
/// than `A_LATCH_RESYNCS_AFTER_MS`); otherwise returned for clearing. A held key keeps its bit at
/// repeats too; `None` (no edge ever seen) counts as quiet.
/// XREF: `resync_pin_main_down`, `the_latch_still_stands`.
fn pin_main_down_bits_to_resync(
    down: u32,
    chords: &[AtomicU64],
    seen_ago_ms: Option<u64>,
    is_down: impl Fn(i32) -> bool,
) -> u32 {
    chords.iter().enumerate().fold(0, |clear, (index, slot)| {
        let bit = 1u32 << index;
        let packed = slot.load(Ordering::Acquire);
        if down & bit == 0 || packed == 0 {
            return clear;
        }
        let main = crate::shell::key_binding::packed_main(packed);
        if main == 0 || is_down(main) || the_latch_still_stands(seen_ago_ms, false) {
            return clear;
        }
        clear | bit
    })
}

/// Clear `PIN_MAIN_DOWN` bits the poll says are up once the hook has been quiet
/// (`A_LATCH_RESYNCS_AFTER_MS`).
///
/// WHY: a missed release leaves a standing bit that makes every later press of that key read as a
/// repeat for the rest of the run. Releases sent to a document are cleared in
/// `let_the_document_have_the_key`; any other loss (caret taken by a full viewer mid-press, hook
/// removed and put back) is answered here against `key_is_down` and the same quiet the trigger
/// latch resyncs by, so the next genuine press is a first press again.
/// XREF: `pin_main_down_bits_to_resync`;
/// `src/shell/explorer_hook/main_loop.rs::run_explorer_hook` calls this beside `trigger_is_held`.
pub(crate) fn resync_pin_main_down() {
    let clear = pin_main_down_bits_to_resync(
        PIN_MAIN_DOWN.load(Ordering::Acquire),
        &PIN_CHORDS,
        the_pin_hook_saw_an_edge_ago(this_runs_ms()),
        crate::shell::key_binding::key_is_down,
    );
    if clear != 0 {
        PIN_MAIN_DOWN.fetch_and(!clear, Ordering::AcqRel);
    }
}

/// Clear `TOGGLE_MAIN_DOWN` bits the poll says are up once the hook has been quiet
/// (`A_LATCH_RESYNCS_AFTER_MS`).
///
/// WHY: a release neither the keyboard nor the mouse hook was given leaves a bit standing and
/// every later press of that key counts nothing. Early-returns on `down == 0`, so an idle tick
/// reads no keyboard state at all.
/// XREF: `resync_pin_main_down`, `src/shell/explorer_hook/main_loop.rs::run_explorer_hook`,
/// `src/ui/preview_window/event_loop.rs::run_preview_window`.
pub(crate) fn resync_toggle_main_down() {
    let down = TOGGLE_MAIN_DOWN.load(Ordering::Acquire);
    if down == 0 {
        return;
    }
    let clear = pin_main_down_bits_to_resync(
        down,
        &TOGGLE_CHORDS,
        the_toggle_hook_saw_an_edge_ago(this_runs_ms()),
        crate::shell::key_binding::key_is_down,
    );
    if clear != 0 {
        TOGGLE_MAIN_DOWN.fetch_and(!clear, Ordering::AcqRel);
    }
}

/// Whether a latched chord still reads as held, given how long ago the hook saw its edge and the
/// poll answer.
///
/// CONTRACT: `Some(ago)` -> `poll_down || ago < A_LATCH_RESYNCS_AFTER_MS` (a just-seen edge stands
/// even when a remap program hides the key from the poll); `None` -> `poll_down`.
/// XREF: `read_trigger_is_held`, `pin_main_down_bits_to_resync` (passes `false` after its own
/// `is_down` check).
fn the_latch_still_stands(seen_ago: Option<u64>, poll_down: bool) -> bool {
    match seen_ago {
        Some(ago) => poll_down || ago < A_LATCH_RESYNCS_AFTER_MS,
        None => poll_down,
    }
}

/// Whether the cached trigger read must be retaken: a new keyboard edge (`last_seq != seq`) or
/// `A_LATCH_RESYNCS_AFTER_MS` of quiet (`saturating_sub`).
/// CONTRACT: `TRIGGER_READ_SEQ`'s `u64::MAX` sentinel differs from every edge count, so the first
/// read is always due.
fn trigger_read_is_due(last_seq: u64, last_at_ms: u64, seq: u64, now_ms: u64) -> bool {
    last_seq != seq || now_ms.saturating_sub(last_at_ms) >= A_LATCH_RESYNCS_AFTER_MS
}

/// Whether the trigger key is held now: hook latch OR live poll, with a stale latch cleared
/// against the poll.
///
/// ORDER: return the cached `TRIGGER_READ_DOWN` when `TRIGGER_CLOCK_ORIGIN` is set and
/// `!trigger_read_is_due`; otherwise ask `read_trigger_is_held`, store `TRIGGER_READ_DOWN`,
/// `TRIGGER_READ_AT_MS`, `TRIGGER_READ_SEQ`, and return it.
/// WHY two readers: a remap program between keyboard and desktop (AutoHotkey, PowerToys, a vendor
/// driver) can hide the key from `GetAsyncKeyState` or from this hook; latch-recent OR poll keeps
/// the trigger working under the first and lets the poll resync the second.
/// WHY lazy resync: a timer would need a thread and the hook path cannot take a lock; the poll
/// runs inside the due read, and the `A_LATCH_RESYNCS_AFTER_MS` quiet also re-polls when a remap
/// changes key state with no hook edge. Between due reads nothing but atomics is touched.
/// XREF: `the_latch_still_stands`, `trigger_read_is_due`, `read_trigger_is_held`.
pub(crate) fn trigger_is_held() -> bool {
    let seq = keyboard_edge_seq();
    let now_ms = this_runs_ms();
    if TRIGGER_CLOCK_ORIGIN.get().is_some()
        && !trigger_read_is_due(
            TRIGGER_READ_SEQ.load(Ordering::Acquire),
            TRIGGER_READ_AT_MS.load(Ordering::Acquire),
            seq,
            now_ms,
        )
    {
        return TRIGGER_READ_DOWN.load(Ordering::Acquire);
    }

    let held = read_trigger_is_held();
    TRIGGER_READ_DOWN.store(held, Ordering::Release);
    TRIGGER_READ_AT_MS.store(now_ms, Ordering::Release);
    TRIGGER_READ_SEQ.store(seq, Ordering::Release);
    held
}

/// Uncached trigger question `trigger_is_held` asks when its cache gate opens; a stale latch
/// (hook quiet) that the poll says is up is cleared here.
fn read_trigger_is_held() -> bool {
    if !the_latch_holds_a_trigger_key() {
        return trigger_poll_is_down();
    }

    if the_latch_still_stands(
        the_hook_saw_an_edge_ago(this_runs_ms()),
        trigger_poll_is_down(),
    ) {
        return true;
    }

    // The latch outlived the hand: hook quiet and poll up, so a release was missed. Clear it and
    // return the fresh poll answer.
    TRIGGER_MAIN_DOWN.store(0, Ordering::Release);
    trigger_poll_is_down()
}

/// ORDER: marks all `slots` bits in `PIN_MAIN_DOWN`; true iff none was set before (first press).
fn pin_first_press(slots: u32) -> bool {
    PIN_MAIN_DOWN.fetch_or(slots, Ordering::AcqRel) & slots == 0
}

/// Whether any `PIN_CHORDS` slot in `slots` has main key `vk` with its companions held now
/// (`packed_press_matches`).
fn pin_chord_matches(vk: i32, slots: u32) -> bool {
    PIN_CHORDS.iter().enumerate().any(|(index, slot)| {
        slots & (1u32 << index) != 0
            && crate::shell::key_binding::packed_press_matches(slot.load(Ordering::Acquire), vk)
    })
}

/// CONTRACT: false iff `pin_owns_caret && is_pin_command` — a focused pin's command key is counted
/// as a command, not also as a `pin_key` press.
fn should_count_pin_press(pin_owns_caret: bool, is_pin_command: bool) -> bool {
    !pin_owns_caret || !is_pin_command
}

/// Spawn the `WH_KEYBOARD_LL` hook thread; the caller joins the handle after `request_stop`
/// (readiness wait in `src/shell/hook_thread.rs::HookThread::spawn`).
pub(crate) fn spawn_key_watcher() -> std::thread::JoinHandle<()> {
    KEY_THREAD.spawn(WH_KEYBOARD_LL, Some(key_hook_proc), "keyboard")
}

/// Wake the hook thread's message pump (`HookThread::request_stop` posts `WM_QUIT`) so `main` can
/// join it.
pub(crate) fn request_stop() {
    KEY_THREAD.request_stop()
}

/// Cursor position for the pin-press snapshot (`(0, 0)` if `GetCursorPos` fails); see
/// `crate::app::seam::note_a_pin_press_at`.
fn current_cursor_point() -> (i32, i32) {
    let mut point = POINT::default();
    if unsafe { GetCursorPos(&mut point) }.is_ok() {
        (point.x, point.y)
    } else {
        (0, 0)
    }
}

/// Whether `foreground` is a valid HWND of a supported listing, lock-free: the hook's half of the
/// press snapshot's foreground answer (see `crate::app::seam::note_a_pin_press_at`).
fn foreground_is_a_listing(foreground: HWND) -> bool {
    !foreground.is_invalid() && crate::app::seam::a_listing_is_previewed(foreground)
}

pub(crate) unsafe extern "system" fn key_hook_proc(
    code: i32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // GOTCHA: every desktop keystroke waits on this callback and Windows removes a hook that
    // answers too slowly; keep it to atomics and a few Win32 calls, and pass on keys this app does
    // not own.
    if code != HC_ACTION as i32 {
        return CallNextHookEx(None, code, wparam, lparam);
    }

    let event = &*(lparam.0 as *const KBDLLHOOKSTRUCT);
    let vk = event.vkCode as i32;
    let message = wparam.0 as u32;

    // Counted before the document check below: every keyboard edge in any window advances the
    // count the Explorer hook's keyboard-polling caches gate on (see `keyboard_edge_seq`).
    if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
        KEYBOARD_EDGE_SEQ.fetch_add(1, Ordering::Release);
        crate::app::seam::wake_the_hook_if_idle_backed_off();
    }

    // INVARIANT: a document window (`src/engines/pdf_viewer.rs::a_documents_window`) is the
    // document's — no pin key, no pin-table key, no Win chord, nothing counted or swallowed; only
    // the global preview shortcut (`note_toggle_edge`) is still counted here.
    let foreground = GetForegroundWindow();
    if a_documents_window(foreground) {
        if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
            let down = matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN);
            if note_toggle_edge(vk, down) {
                crate::app::seam::wake_preview_loop();
            }

            // GOTCHA: `Prioritize Shortcuts` reclaims the pin key from a document's page while a
            // pin is up: a matching press is swallowed and counted as a pin press; the release
            // passes on and is cleared by `let_the_document_have_the_key` below. A press whose
            // chord companions are not held (plain Space under `ctrl+space`) marks the latch down
            // and goes to the page (`pin_first_press` below).
            if down
                && pin_shortcut_is_the_pins_in_a_document(
                    PIN_SHORTCUTS_PRIORITIZE.load(Ordering::Acquire),
                    crate::app::seam::the_pin_is_up(),
                    pin_main_slots(vk) != 0,
                )
            {
                let main_slots = pin_main_slots(vk);
                note_pin_edge();
                if pin_chord_matches(vk, main_slots) {
                    if pin_first_press(main_slots) {
                        crate::app::seam::note_a_pin_press_at(
                            current_cursor_point(),
                            foreground_is_a_listing(foreground),
                        );
                        crate::app::seam::wake_preview_loop();
                    }
                    return LRESULT(1);
                }
                // Not this key's chord (`pin_chord_matches` false, e.g. plain Space under a
                // `ctrl+space` pin key): mark the latch down so its repeat is not a press, and let
                // the page have the key.
                let _ = pin_first_press(main_slots);
            }
        }
        let_the_document_have_the_key(vk, message);
        return CallNextHookEx(None, code, wparam, lparam);
    }

    // Preview shortcut: counted wherever pressed (`note_toggle_edge`), never swallowed by this
    // path, and a repeat is not a press; another program's F7 is that program's.
    let main_slots = pin_main_slots(vk);
    if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
        let down = matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN);
        if note_toggle_edge(vk, down) {
            crate::app::seam::wake_preview_loop();
        }

        // A navigation/type-ahead key-down with no Ctrl/Alt and a supported listing in front bumps
        // the ticket the cold-pin keyboard-vs-mouse question reads
        // (`note_a_keyboard_navigation_action`); typing in Notepad/Edge is not a listing. The pin
        // key's main key is excluded (`main_slots == 0`): it requests the pin, not a walk.
        if down
            && main_slots == 0
            && is_navigation_or_typeahead_virtual_key(vk)
            && is_navigation_or_typeahead_key(
                vk,
                crate::shell::key_binding::key_is_down(VK_CONTROL.0 as i32),
                crate::shell::key_binding::key_is_down(VK_MENU.0 as i32),
            )
            && !foreground.is_invalid()
            && crate::app::seam::a_listing_is_previewed(foreground)
        {
            crate::app::seam::note_a_keyboard_navigation_action();
        }

        // Trigger key latch is state, not a press: nothing counted or swallowed, and keys pressed
        // in any program are latched (the tick asks whether the hand is still on it, see
        // `trigger_is_held`).
        note_trigger_edge(&TRIGGER_CHORDS, &TRIGGER_MAIN_DOWN, vk, down);
    }

    let command = pin_key_command(vk);
    let caret = if command.is_some() {
        crate::app::seam::the_pin_of_the_window(GetForegroundWindow().0 as u64)
    } else {
        None
    };

    if main_slots != 0 {
        if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
            note_pin_edge();
        }
        match message {
            // A held key repeats as another key-down; a press is a main key not already down (see
            // `PIN_MAIN_DOWN`). `pin_first_press` marks the slots down before the companion check,
            // so an out-of-order chord's later repeat cannot become a press.
            WM_KEYDOWN | WM_SYSKEYDOWN if pin_first_press(main_slots) => {
                if should_count_pin_press(caret.is_some(), command.is_some())
                    && pin_chord_matches(vk, main_slots)
                {
                    crate::app::seam::note_a_pin_press_at(
                        current_cursor_point(),
                        foreground_is_a_listing(foreground),
                    );
                    crate::app::seam::wake_preview_loop();
                }
            }
            WM_KEYUP | WM_SYSKEYUP => {
                PIN_MAIN_DOWN.fetch_and(!main_slots, Ordering::AcqRel);
            }
            _ => {}
        }
    }

    // A standing pin answers these by swallowing, but only while the caret is in one of its two
    // windows (`pin_owns_caret`): the pin's window eats them anyway, while FFmpeg's window does
    // not and an arrow reaching it is a seek.
    if let Some(command) = command {
        let owns_caret = caret.is_some();

        // ORDER: Win chords are answered before the key table: no table counter, no toggle flag,
        // press and release both swallowed (a release passed on reaches the window behind the pin).
        // `Win`+Down = Minimize, `Win`+Shift+Left/Right = MoveLeft/MoveRight; other Win+arrows are
        // Swallowed. Presses count per message (repeats included: a held `Win`+Left is a display
        // hop).
        // GOTCHA: a find bar does not stand Win chords down — the bar's own table would read the
        // arrow as a caret move in its query (`the_pin_answers_key` is never reached).
        if let Some((caret, chord)) = caret.and_then(|caret| {
            pin_win_chord(vk, a_win_key_is_down(), the_shift_key_is_down())
                .map(|chord| (caret, chord))
        }) {
            // GOTCHA: a Win chord arrives as a system key (`WM_SYSKEYDOWN`), so count both
            // `WM_KEYDOWN` and `WM_SYSKEYDOWN`; `pin_key_message_acts` (plain `WM_KEYDOWN` only) is
            // the pin window's rule, and that window never sees a Win chord (`a_win_chord_takes`).
            if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN) {
                if let Some(counted) = chord.counted() {
                    crate::app::seam::note_a_pin_win_chord(caret, counted);
                    crate::app::seam::wake_preview_loop();
                }
            }

            return LRESULT(1);
        }

        // Suppressed-key flags (`PIN_KEY_DOWN`, `PIN_RETURN_DOWN`) are read and updated once per
        // message; `pin_toggle_held_after` clears one whenever the caret is not this pin's. The
        // value passed on to `the_pin_answers_key` is the pre-update `toggle_was_down` (previous
        // message's held state), so a first press is a `Command` and a repeat `Swallowed`.
        let pin_flag = pin_suppressed_down_flag(command);
        let toggle_was_down = pin_flag
            .map(|flag| flag.load(Ordering::Acquire))
            .unwrap_or(false);
        if let Some(flag) = pin_flag {
            let held = pin_toggle_held_after(command, message, owns_caret, toggle_was_down);
            if held != toggle_was_down {
                flag.store(held, Ordering::Release);
            }
        }

        // Find-bar/playlist-search flags are per-block (`the_find_bar_is_up(caret) ||
        // the_playlist_search_is_up(caret)`); another block's field does not gate this pin.
        if let Some(caret) = caret {
            // CONTRACT: `the_pin_answers_key`'s first arm is `field_up -> PassedOn` for every
            // message, so `TranslateMessage` can still make the field's `WM_CHAR`.
            match the_pin_answers_key(
                command,
                message,
                crate::app::seam::the_find_bar_is_up(caret)
                    || crate::app::seam::the_playlist_search_is_up(caret),
                toggle_was_down,
            ) {
                PinKeyAnswer::PassedOn => {}
                PinKeyAnswer::Command(counted) => {
                    // Space matching a pin chord counts as `PIN_COMMAND_PIN_KEY` (13), not
                    // `PIN_COMMAND_TOGGLE_PLAYBACK` (3): the loop answers the second press of the
                    // pin shortcut (close the pin / restore the bubble, unless the file's own Space
                    // shortcut is in charge — `src/ui/preview_window/pin_geometry.rs::PinCommand::PinKey`).
                    let counted = if counted == PIN_COMMAND_TOGGLE_PLAYBACK as u8
                        && pin_chord_matches(vk, main_slots)
                    {
                        crate::app::seam::PIN_COMMAND_PIN_KEY
                    } else {
                        counted
                    };
                    crate::app::seam::note_a_pin_key_command(caret, counted);
                    #[cfg(test)]
                    PIN_KEY_COUNTED.fetch_add(1, Ordering::Relaxed);
                    // Wake the preview loop though the count is only an atomic: otherwise the tick
                    // waits `STATIC_PIN_WAIT_MS` (50 ms, rounded up to the 15.6 ms system timer
                    // tick — `src/ui/preview_window/tick.rs`), and the caret is the mark the reader
                    // who pressed the key watches for (`crate::app::seam::wake_preview_loop`).
                    crate::app::seam::wake_preview_loop();
                    return LRESULT(1);
                }
                PinKeyAnswer::Swallowed => return LRESULT(1),
            }
        }
    }

    CallNextHookEx(None, code, wparam, lparam)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `the_latch_still_stands`: a hook-seen edge younger than `A_LATCH_RESYNCS_AFTER_MS` stands
    /// whatever the poll says; at or past the bound the poll decides; `None` (no edge seen) is
    /// poll-only.
    #[test]
    fn a_latch_resyncs_when_it_was_not_seen_for() {
        assert!(
            the_latch_still_stands(Some(0), false),
            "an edge the hook has just seen is a hand, whatever the poll says"
        );
        assert!(the_latch_still_stands(
            Some(A_LATCH_RESYNCS_AFTER_MS - 1),
            false
        ));
        assert!(
            !the_latch_still_stands(Some(A_LATCH_RESYNCS_AFTER_MS), false),
            "a latch the hook has been quiet about for long is let go where the poll says up"
        );
        assert!(
            the_latch_still_stands(Some(A_LATCH_RESYNCS_AFTER_MS), true),
            "a hand still on the key is a hand the poll can see"
        );
        assert!(!the_latch_still_stands(None, false));
        assert!(the_latch_still_stands(None, true));
    }

    /// `pin_main_down_bits_to_resync`: a standing bit is cleared when the hook is quiet
    /// (`>= A_LATCH_RESYNCS_AFTER_MS`) and the poll says up; a key polling down keeps it; a
    /// just-seen edge (`Some(0)`) keeps it even when the poll says up (a remap program can hide
    /// the key from the poll — `the_latch_still_stands`).
    #[test]
    fn a_pin_main_bit_left_down_by_a_missed_release_resyncs_when_the_hook_has_been_quiet() {
        let packed = crate::shell::key_binding::packed_binding(
            &crate::shell::key_binding::parse_binding("space").expect("a binding"),
        );
        let table: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = 0b1;

        assert_eq!(
            pin_main_down_bits_to_resync(down, &table, Some(A_LATCH_RESYNCS_AFTER_MS), |_| false),
            down,
            "quiet hook, poll up: the bit a missed release left standing is let go"
        );
        assert_eq!(
            pin_main_down_bits_to_resync(down, &table, Some(A_LATCH_RESYNCS_AFTER_MS), |_| true),
            0,
            "a hand still on the key polls down and keeps its bit"
        );
        assert_eq!(
            pin_main_down_bits_to_resync(down, &table, Some(0), |_| false),
            0,
            "an edge the hook has just seen stands whatever the poll says"
        );
        assert_eq!(
            pin_main_down_bits_to_resync(0, &table, Some(A_LATCH_RESYNCS_AFTER_MS), |_| false),
            0,
            "a bit that is not latched has nothing to resync"
        );
    }

    /// `chords_bind_main` reads the packed table: `mouse3` is a bound main key, unbound buttons
    /// and keyboard-only bindings are not. The explorer hook's pick road
    /// (`src/shell/explorer_hook/input.rs::mouse_buttons`) reads this table rather than `CONFIG`,
    /// which a hook callback may not lock.
    #[test]
    fn a_mouse_pin_key_is_read_off_the_pin_chords() {
        let binding =
            crate::shell::key_binding::parse_binding("mouse3,space").expect("the built-in pin key");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        let table: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));

        assert!(
            chords_bind_main(&table, 0x04),
            "mouse3 is the main key of its own chord"
        );
        assert!(
            !chords_bind_main(&table, 0x01) && !chords_bind_main(&table, 0x02),
            "the left and right buttons are no pin key"
        );
        assert!(
            !chords_bind_main(&table, 0x05),
            "a button nothing binds is no pin key"
        );

        let keyboard_only =
            crate::shell::key_binding::parse_binding("space").expect("a keyboard-only pin key");
        let packed = crate::shell::key_binding::packed_binding(&keyboard_only);
        let table: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        assert!(
            !chords_bind_main(&table, 0x04),
            "a press button nothing binds is no mouse pin key"
        );
    }

    /// `a_mouse_button_is_the_pin_key` reads the run's `PIN_CHORDS`: bound middle/extra buttons
    /// are the pin key, unbound extra buttons and left/right are not. The wheel hook checks this
    /// before counting a button as a mouse action
    /// (`src/shell/wheel_input.rs::wheel_hook_proc`).
    #[test]
    fn a_mouse_button_is_the_pin_key_reads_the_bound_pin_chords() {
        struct RestorePinChords([u64; crate::shell::key_binding::MAX_ALTERNATIVES]);
        impl Drop for RestorePinChords {
            fn drop(&mut self) {
                for (slot, value) in PIN_CHORDS.iter().zip(self.0) {
                    slot.store(value, Ordering::Release);
                }
            }
        }
        let _restore = RestorePinChords(std::array::from_fn(|index| {
            PIN_CHORDS[index].load(Ordering::Acquire)
        }));

        let binding =
            crate::shell::key_binding::parse_binding("mouse3,space").expect("the built-in pin key");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        for (slot, value) in PIN_CHORDS.iter().zip(packed) {
            slot.store(value, Ordering::Release);
        }

        assert!(
            a_mouse_button_is_the_pin_key(0x04),
            "mouse3 is the main key of its own chord"
        );
        assert!(
            !a_mouse_button_is_the_pin_key(0x05) && !a_mouse_button_is_the_pin_key(0x06),
            "extra buttons no chord binds are no pin key"
        );
        assert!(
            !a_mouse_button_is_the_pin_key(0x01) && !a_mouse_button_is_the_pin_key(0x02),
            "the left and right buttons are press buttons, never the pin key"
        );
    }

    /// `is_navigation_or_typeahead_key`: plain arrows, Home/End/PageUp/PageDown, number-row and
    /// numpad digits and letters count; Ctrl or Alt makes a chord; other keys are neither.
    #[test]
    fn navigation_and_typeahead_keys_are_read_without_ctrl_or_alt() {
        for vk in [0x25, 0x26, 0x27, 0x28, 0x24, 0x23, 0x21, 0x22] {
            assert!(
                is_navigation_or_typeahead_key(vk, false, false),
                "0x{vk:x} is a navigation key"
            );
            assert!(
                !is_navigation_or_typeahead_key(vk, true, false)
                    && !is_navigation_or_typeahead_key(vk, false, true),
                "0x{vk:x} with Ctrl or Alt is a chord, not navigation"
            );
        }
        for vk in [0x30, 0x39, 0x60, 0x69, 0x41, 0x5A] {
            assert!(
                is_navigation_or_typeahead_key(vk, false, false),
                "0x{vk:x} is a type-ahead key"
            );
            assert!(
                !is_navigation_or_typeahead_key(vk, true, false)
                    && !is_navigation_or_typeahead_key(vk, false, true),
                "0x{vk:x} with Ctrl or Alt is a shortcut, not type-ahead"
            );
        }
        for vk in [0x20, 0x0D, 0x09, 0x1B, 0x08, 0x2D, 0x2E, 0x71, 0x72] {
            assert!(
                !is_navigation_or_typeahead_key(vk, false, false),
                "0x{vk:x} is neither navigation nor type-ahead"
            );
        }
    }

    /// `note_trigger_edge`/`main_slots_of`: the latch is one bit per slot by main key only;
    /// companions are not checked at latch time, so an out-of-order chord still latches its main
    /// key, and a release clears only that main key's bit.
    #[test]
    fn the_latch_holds_a_trigger_chord_until_its_release_arrives() {
        let packed = crate::shell::key_binding::packed_binding(
            &crate::shell::key_binding::parse_binding("ctrl+alt,space").expect("a binding"),
        );
        let table: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = AtomicU32::new(0);

        assert_eq!(
            main_slots_of(&table, 0x12),
            0b1,
            "`ctrl+alt`'s main key is alt"
        );
        assert_eq!(
            main_slots_of(&table, 0x20),
            0b10,
            "the second slot is space"
        );
        assert_eq!(
            main_slots_of(&table, 0x11),
            0,
            "ctrl is a companion, not a main key"
        );
        assert_eq!(
            main_slots_of(&table, 0x7A),
            0,
            "a key nothing binds is no slot"
        );

        note_trigger_edge(&table, &down, 0x12, true);
        note_trigger_edge(&table, &down, 0x20, true);
        assert_eq!(down.load(Ordering::Acquire), 0b11);

        note_trigger_edge(&table, &down, 0x12, false);
        assert_eq!(
            down.load(Ordering::Acquire),
            0b10,
            "an alt release is alt's bit only"
        );
    }

    #[test]
    fn every_key_the_settings_can_name_is_read_the_way_the_file_writes_it() {
        assert_eq!(key_to_vk("space"), Some(0x20));
        assert_eq!(key_to_vk(" Space "), Some(0x20));
        assert_eq!(key_to_vk("alt"), Some(0x12));
        assert_eq!(key_to_vk("ralt"), Some(0xA5));
        assert_eq!(key_to_vk("a"), Some(0x41));
        assert_eq!(key_to_vk("7"), Some(0x37));
        assert_eq!(key_to_vk("f8"), Some(0x77));
        assert_eq!(key_to_vk("F24"), Some(0x87));

        assert_eq!(key_to_vk("nonsense"), None);
        assert_eq!(key_to_vk("f25"), None);
        assert_eq!(key_to_vk(""), None);
    }

    /// `pin_key_command` maps every virtual key a standing pin answers to the same command index
    /// `src/ui/preview_window/window_proc.rs::hook_pin_key_command` decodes, and no other key; a
    /// key in one table and not the other would be acted on and also passed on. Agreement is
    /// guarded by
    /// `src/ui/preview_window/tests/pin_input.rs::the_hook_and_the_pin_window_answer_the_same_keys_the_same_way`.
    #[test]
    fn the_keys_a_standing_pin_answers_are_the_keys_the_pin_window_answers() {
        // Every virtual key the hook reads as a command, with the index
        // `hook_pin_key_command` decodes in the pin window.
        assert_eq!(
            pin_key_command(0x25),
            Some(0),
            "VK_LEFT is the previous file"
        );
        assert_eq!(
            pin_key_command(0x26),
            Some(5),
            "VK_UP is the page's caret a line back, which is a walk of the folder to a window with \
             no page in it"
        );
        assert_eq!(pin_key_command(0x27), Some(1), "VK_RIGHT is the next file");
        assert_eq!(
            pin_key_command(0x28),
            Some(7),
            "VK_DOWN is the page's caret a line on, and the same window walks on for it"
        );
        assert_eq!(pin_key_command(0x1B), Some(2), "VK_ESCAPE closes the pin");
        assert_eq!(
            pin_key_command(0x20),
            Some(3),
            "VK_SPACE holds the file or lets it go"
        );
        assert_eq!(
            pin_key_command(0x54),
            Some(4),
            "VK_T is the next subtitle track"
        );
        assert_eq!(
            pin_key_command(0x21),
            Some(6),
            "VK_PRIOR is the page key: a screenful back, where an arrow is a line"
        );
        assert_eq!(
            pin_key_command(0x22),
            Some(8),
            "and VK_NEXT is the screenful on"
        );
        assert_eq!(
            pin_key_command(0x24),
            Some(9),
            "VK_HOME is the beginning of the pin's playlist, and of a page's line where the page\n             has the caret"
        );
        assert_eq!(
            pin_key_command(0x23),
            Some(10),
            "and VK_END is the end of it"
        );
        assert_eq!(
            pin_key_command(0x72),
            Some(11),
            "VK_F3 takes the page to the next place its selection appears"
        );
        assert_eq!(
            pin_key_command(0x0D),
            Some(12),
            "VK_RETURN plays the row a sound's band has picked"
        );

        // Unbound keys map to `None` so the hook passes them on: a letter being typed into a
        // rename in the window behind the pin must not be eaten.
        assert_eq!(pin_key_command(0x41), None, "VK_A is not this app's key");
        assert_eq!(
            pin_key_command(0x0D),
            Some(12),
            "VK_RETURN plays the row a sound's band has picked"
        );

        // Every command index in the table must be a reserved counter slot
        // (`< PIN_COMMAND_COUNT`), or it lands in a counter nothing drains.
        assert!(
            PIN_KEY_COMMANDS
                .iter()
                .all(|(_, command)| (*command as usize) < PIN_COMMAND_COUNT),
            "a command of `PIN_KEY_COMMANDS` is outside the counters reserved for them"
        );

        // The toggle is referenced by name because `pin_suppressed_down_flag` asks about it by
        // name; the table holds exactly one toggle row (`Space`).
        assert_eq!(
            pin_key_command(0x20),
            Some(PIN_COMMAND_TOGGLE_PLAYBACK as u8),
            "the toggle is the key a pinned window's own play/pause is bound to"
        );
        assert_eq!(
            PIN_KEY_COMMANDS
                .iter()
                .filter(|(_, command)| *command as usize == PIN_COMMAND_TOGGLE_PLAYBACK)
                .count(),
            1,
            "exactly one key of the table is the toggle, which is `Space`"
        );
    }

    /// A key-down is a command for every pin key except the two suppressed ones
    /// (`PIN_COMMAND_TOGGLE_PLAYBACK`, `PIN_COMMAND_PLAY_ROW`): a held arrow or `T` repeats at
    /// Windows' repeat rate, while a held Space or Return is swallowed as a repeat
    /// (`pin_key_press_is_a_command`).
    #[test]
    fn only_the_toggle_turns_a_repeat_into_no_command() {
        assert!(
            pin_key_press_is_a_command(0, false),
            "a first press of a key that walks the folder is one walk"
        );
        assert!(
            pin_key_press_is_a_command(0, true),
            "a held arrow walks the folder at Windows' repeat rate, which is what holding one is for"
        );
        assert!(
            pin_key_press_is_a_command(4, true),
            "a held `T` asks for the next subtitle track per repeat, and a step of it is a relaunch"
        );
        assert!(
            pin_key_press_is_a_command(PIN_COMMAND_TOGGLE_PLAYBACK as u8, false),
            "a Space press is one hold of the film"
        );
        assert!(
            !pin_key_press_is_a_command(PIN_COMMAND_TOGGLE_PLAYBACK as u8, true),
            "a Space still held is not another hold, which would leave a film flickering"
        );
        assert!(
            pin_key_press_is_a_command(PIN_COMMAND_PLAY_ROW as u8, false),
            "a Return press is one play of the picked row — or one hand-over where there is none"
        );
        assert!(
            !pin_key_press_is_a_command(PIN_COMMAND_PLAY_ROW as u8, true),
            "a Return still held is not another, which would hand the file over at the repeat rate \
             — in a detached window, which stays up for the asking, without limit"
        );
    }

    /// `pin_toggle_held_after`: when the caret is not this pin's (`owns_caret == false`), a
    /// suppressed key's flag is cleared on any message about it, so a Space/Return released after
    /// focus left the pin cannot leave `PIN_KEY_DOWN`/`PIN_RETURN_DOWN` standing as a swallow-all
    /// repeat. With the caret in the pin: plain `WM_KEYDOWN` -> true, `WM_KEYUP` -> false, other
    /// message classes keep the old value; messages about other pin keys leave the flag as found
    /// (`pin_suppressed_down_flag` returns `None`).
    #[test]
    fn a_space_released_over_another_window_does_not_stick_down_in_the_table() {
        let space = PIN_COMMAND_TOGGLE_PLAYBACK as u8;

        assert!(
            !pin_toggle_held_after(space, WM_KEYUP, false, true),
            "the release went to the window the caret is in, so nothing this hook is given clears a \
             flag it is still standing on — and the next Space over the pin would be swallowed as \
             the repeat of one nobody is holding"
        );
        assert!(
            pin_toggle_held_after(space, WM_KEYDOWN, true, true),
            "while the caret is still the pin's, a Space down is a Space held, and its repeats are \
             swallowed rather than answered"
        );
        assert!(
            pin_toggle_held_after(space, WM_KEYDOWN, true, false),
            "and a first Space down is a hold of the film, which is the press the counter takes"
        );
        assert!(
            !pin_toggle_held_after(space, WM_KEYUP, true, true),
            "a release where the hook can see it is the ordinary end of the hold"
        );

        // `pin_suppressed_down_flag(0)` is `None`, so a message about a non-suppressed key leaves
        // the flag as found even when the caret is not the pin's.
        assert!(
            pin_toggle_held_after(0, WM_KEYUP, false, true),
            "a walk's release says nothing about whether a Space is held, and the caret's loss is \
             reconciled on the toggle's own messages rather than on every key of the table"
        );
        assert!(
            !pin_toggle_held_after(0, WM_KEYDOWN, false, false),
            "and a walk's press leaves the flag exactly as it found it, which here is nothing \
             standing"
        );

        // Play-row's flag is the toggle's twin: `Return` also suppresses repeats, and a `Return`
        // message without the pin caret clears `PIN_RETURN_DOWN` the same way.
        let play_row = PIN_COMMAND_PLAY_ROW as u8;
        assert!(
            pin_toggle_held_after(play_row, WM_KEYDOWN, true, false),
            "a first Return down stands, so its repeats are swallowed rather than answered"
        );
        assert!(
            !pin_toggle_held_after(play_row, WM_KEYUP, false, true),
            "and a Return released over the window behind the pin is let go for the same reason a \
             Space's is: the next Return over the pin is a press, not a held key's repeat"
        );
    }

    /// `pin_key_message_acts` (shared with the pin window's `pinned_key_message_command`): only
    /// plain `WM_KEYDOWN` is a command; `WM_SYSKEYDOWN`, `WM_KEYUP` and `WM_SYSKEYUP` are not, so a
    /// chord such as `Alt`+F4 or `Alt`+Tab is never counted/acted on and a release only ends a
    /// hold.
    #[test]
    fn a_chord_is_not_a_key_the_pin_answers() {
        assert!(
            pin_key_message_acts(WM_KEYDOWN),
            "a key pressed plainly is what a standing pin answers, and what the hook counts"
        );
        assert!(
            !pin_key_message_acts(WM_SYSKEYDOWN),
            "a key held with a modifier is not a walk and not a hold, so nothing is counted for it"
        );
        assert!(
            !pin_key_message_acts(WM_KEYUP),
            "and a release is not a command either — it is what lets a held one go"
        );
        assert!(
            !pin_key_message_acts(WM_SYSKEYUP),
            "nor is the release of a chord"
        );
    }

    /// `pin_win_chord`: `Win`+Down = `Minimize`; `Win`+Shift+Left/Right =
    /// `MoveLeft`/`MoveRight`; every other Win+arrow = `Swallowed` (Win+Up maximizes and
    /// Win+Left/Right snap a box the pin owns; passing one on walks a listing behind the pin). No
    /// Win key -> `None`.
    #[test]
    fn a_win_chord_is_answered_by_the_pin_rather_than_by_the_key_table() {
        for (vk, shift_down, expected, name) in [
            (
                0x28,
                false,
                PinWinChord::Minimize,
                "Win+Down is the pin's own minimize",
            ),
            (
                0x25,
                true,
                PinWinChord::MoveLeft,
                "Win+Shift+Left carries it left",
            ),
            (
                0x27,
                true,
                PinWinChord::MoveRight,
                "and Win+Shift+Right carries it right",
            ),
            (
                0x25,
                false,
                PinWinChord::Swallowed,
                "Win+Left snaps, so it is swallowed",
            ),
            (0x27, false, PinWinChord::Swallowed, "so is Win+Right"),
            (0x26, false, PinWinChord::Swallowed, "and Win+Up maximizes"),
            (0x26, true, PinWinChord::Swallowed, "so is Win+Shift+Up"),
            (0x28, true, PinWinChord::Swallowed, "and Win+Shift+Down"),
        ] {
            assert_eq!(
                pin_win_chord(vk, true, shift_down),
                Some(expected),
                "{name}"
            );
        }

        // The loop is notified only for the three actionable chords (indices 0/1/2); `Swallowed`
        // has no counter.
        assert_eq!(PinWinChord::Minimize.counted(), Some(0));
        assert_eq!(PinWinChord::MoveLeft.counted(), Some(1));
        assert_eq!(PinWinChord::MoveRight.counted(), Some(2));
        assert_eq!(PinWinChord::Swallowed.counted(), None);

        // Counted chord indices must be inside `PIN_WIN_CHORD_COUNT` (`src/app/seam.rs`), or a
        // chord is swallowed into a counter nothing drains.
        for chord in [
            PinWinChord::Minimize,
            PinWinChord::MoveLeft,
            PinWinChord::MoveRight,
        ] {
            assert!(
                (chord.counted().unwrap_or(u8::MAX) as usize)
                    < crate::app::seam::PIN_WIN_CHORD_COUNT,
                "{chord:?} is counted outside the counters reserved for the chords"
            );
        }

        // No Win key held: every pin-table key maps to `None` (arrows walk the folder as before,
        // Shift or not).
        for vk in PIN_KEY_COMMANDS.iter().map(|(vk, _)| *vk) {
            for shift_down in [false, true] {
                assert_eq!(
                    pin_win_chord(vk, false, shift_down),
                    None,
                    "0x{vk:x} under no Win key is the key this hook has always answered"
                );
            }
        }

        // Non-arrow keys under Win stay `None`: the Shell answers them (`Win`+Space = keyboard
        // layout, `Win`+T = taskbar); `a_win_chord_takes` must agree.
        for vk in [0x20, 0x54, 0x1B, 0x21, 0x22, 0x24, 0x23, 0x72, 0x0D, 0x41] {
            for shift_down in [false, true] {
                assert_eq!(
                    pin_win_chord(vk, true, shift_down),
                    None,
                    "0x{vk:x} is not an arrow"
                );
                assert!(
                    !a_win_chord_takes(vk, true),
                    "and the window is told the same"
                );
            }
        }

        // `a_win_chord_takes` (the pin window's question) is true for the four arrows under Win
        // whichever way Shift is held, false without Win; it answers with a swallow, not a chord.
        for vk in [0x25, 0x26, 0x27, 0x28] {
            assert!(
                a_win_chord_takes(vk, true),
                "0x{vk:x} under Win is the Shell's"
            );
            assert!(
                !a_win_chord_takes(vk, false),
                "and with no Win key held it is the pin's"
            );
        }
    }

    /// Find bar up (`PIN_FIND_BAR_UP`, `PIN_PLAYLIST_SEARCH_UP`): `the_pin_answers_key` returns
    /// `PassedOn` for every message/key so the key-down reaches `TranslateMessage` and becomes a
    /// `WM_CHAR`; Space/`T` then type into the field (the bar's key table reads only editing keys —
    /// `src/ui/preview_window/text_find.rs::key_edit_with`).
    #[test]
    fn a_find_bar_that_is_up_passes_on_every_key_the_pin_answers() {
        for (vk, command) in PIN_KEY_COMMANDS {
            assert_eq!(
                the_pin_answers_key(command, WM_KEYDOWN, true, false),
                PinKeyAnswer::PassedOn,
                "`{vk:#x}` is the field's while a bar is up, so the key-down has to reach the \
                 window the field lives in or the character it types never exists"
            );
            assert_eq!(
                the_pin_answers_key(command, WM_KEYDOWN, false, false),
                PinKeyAnswer::Command(command),
                "and with no bar up `{vk:#x}` is swallowed and counted exactly as it always was"
            );
        }

        // The other arms differ: without a bar a chord/release (`WM_SYSKEYDOWN`/`WM_KEYUP`/
        // `WM_SYSKEYUP`) is swallowed; with a bar all pass on; a held toggle is swallowed without a
        // bar and passed on with one.
        for message in [WM_SYSKEYDOWN, WM_KEYUP, WM_SYSKEYUP] {
            assert_eq!(
                the_pin_answers_key(0, message, true, false),
                PinKeyAnswer::PassedOn,
                "{message:#x} is the field's too: a bar cannot leave the key that let go of it \
                 behind in a window it never saw"
            );
            assert_eq!(
                the_pin_answers_key(0, message, false, false),
                PinKeyAnswer::Swallowed,
                "while the pin's own window throws it away, and the hook does the same"
            );
        }

        assert_eq!(
            the_pin_answers_key(
                PIN_COMMAND_TOGGLE_PLAYBACK as u8,
                WM_KEYDOWN,
                true,
                true
            ),
            PinKeyAnswer::PassedOn,
            "a Space typed into a query is a Space, whether or not a film would have counted it as \
             the repeat of one held"
        );
        assert_eq!(
            the_pin_answers_key(PIN_COMMAND_TOGGLE_PLAYBACK as u8, WM_KEYDOWN, false, true),
            PinKeyAnswer::Swallowed,
            "and with the bar away the held toggle is still swallowed rather than answered twice"
        );
        assert_eq!(
            the_pin_answers_key(PIN_COMMAND_TOGGLE_PLAYBACK as u8, WM_KEYDOWN, false, false),
            PinKeyAnswer::Command(PIN_COMMAND_TOGGLE_PLAYBACK as u8),
            "and a first Space is the hold it always was"
        );
    }

    /// `pin_owns_caret`: only the pin's owner window or its published player window owns keys; a
    /// pin over a listing does not steal arrows, and a closed pin's stale handles own nothing.
    #[test]
    fn a_key_is_only_taken_from_the_caret_while_this_pin_owns_the_window_it_is_in() {
        let owner = 0x1000;
        let video = 0x2000;

        assert!(
            pin_owns_caret(owner, video, owner),
            "the pin's own window is this app's, and a key in it is the pin's"
        );
        assert!(
            pin_owns_caret(owner, video, video),
            "FFmpeg's window belongs to the pin for as long as the pin is up, which is the whole of \
             what stops an arrow from reaching the player as a seek"
        );

        // A picture pin publishes video == 0; passing the old handle as foreground must not
        // match.
        assert!(
            !pin_owns_caret(owner, 0, video),
            "with no player published there is no window of this pin's to take a key in"
        );

        // Any other foreground window (listing behind the pin, rename field, another program)
        // keeps its own keys; the hook is not a global remap.
        assert!(
            !pin_owns_caret(owner, video, 0x3000),
            "a window that is not this pin's keeps its own keys, whatever the pin is showing"
        );
        assert!(
            !pin_owns_caret(owner, video, 0),
            "no window in front at all is not the pin's window"
        );

        // A just-closed pin leaves stale handles for a tick: owner == 0 must own nothing, nor may
        // a player outliving its pin.
        assert!(
            !pin_owns_caret(0, 0, owner),
            "with no pin published there is no pin that could own the caret"
        );
        assert!(
            !pin_owns_caret(0, video, video),
            "a player that outlived its pin by a tick does not own the caret either"
        );
    }

    /// `note_key_edge`: a mouse pin button is counted at the hook edge with the keyboard hook's
    /// edge rule — once per physical press, release clears; duplicate alternatives for one main
    /// key share the latch and count one press.
    #[test]
    fn a_mouse_button_press_is_counted_once_per_edge() {
        let binding = crate::shell::key_binding::parse_binding("mouse3,mouse3").expect("two slots");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        let chords: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = AtomicU32::new(0);
        let presses = AtomicU32::new(0);
        let note = |vk, is_down| {
            note_key_edge(&chords, &down, Presses::Once(&presses), vk, is_down, || {
                true
            })
        };

        assert!(
            !note(0x05, true),
            "a button the binding does not name is not a press"
        );
        assert!(note(0x04, true), "the middle button is the binding");
        assert_eq!(presses.load(Ordering::Acquire), 1);
        assert_eq!(
            down.load(Ordering::Acquire),
            0b11,
            "every slot for that main key is marked down, not just the one that counted"
        );

        assert!(
            !note(0x04, true),
            "a second down with no release in between is not a press"
        );
        assert_eq!(presses.load(Ordering::Acquire), 1);

        assert!(!note(0x04, false), "a release counts nothing of its own");
        assert_eq!(down.load(Ordering::Acquire), 0);

        assert!(
            note(0x04, true),
            "and the next press after it is a press again"
        );
        assert_eq!(presses.load(Ordering::Acquire), 2);
    }

    /// Preview shortcut is edge-triggered like the pin key: one toggle per press, counted wherever
    /// pressed; a release allows the next press.
    #[test]
    fn the_preview_shortcut_toggles_once_per_press() {
        let binding = crate::shell::key_binding::parse_binding("f7").expect("a key");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        let chords: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = AtomicU32::new(0);
        let presses = AtomicU32::new(0);
        let note = |is_down| {
            // Production passes the same `|| true` gate as `note_toggle_edge`: counted wherever
            // pressed.
            note_key_edge(
                &chords,
                &down,
                Presses::Once(&presses),
                0x76,
                is_down,
                || true,
            )
        };

        assert!(note(true), "a press toggles, wherever it was made");
        assert_eq!(presses.load(Ordering::Acquire), 1);
        assert!(!note(true), "and holding it does not toggle again");
        assert_eq!(
            down.load(Ordering::Acquire),
            1,
            "the key is marked down while held"
        );
        assert!(!note(false), "a release counts nothing");
        assert!(note(true), "and the next press toggles again");
        assert_eq!(presses.load(Ordering::Acquire), 2);
    }

    /// Toggle shortcut with two hands (`f7,mouse4`): the keyboard hook counts F7 once per press,
    /// the mouse hook calls `note_toggle_mouse_button` for mouse4 through the same latch; a
    /// standing bit from a missed release is kept while the hook edge is recent, then cleared by
    /// `resync_toggle_main_down` once quiet and poll-up, so the next press counts again.
    #[test]
    fn the_toggle_counts_the_hook_and_a_mouse_button_and_resyncs_a_missed_release() {
        struct RestoreToggle {
            chords: [u64; crate::shell::key_binding::MAX_ALTERNATIVES],
            main_down: u32,
            presses: u32,
            last_edge_ms: u64,
        }
        impl Drop for RestoreToggle {
            fn drop(&mut self) {
                for (slot, value) in TOGGLE_CHORDS.iter().zip(self.chords) {
                    slot.store(value, Ordering::Release);
                }
                TOGGLE_MAIN_DOWN.store(self.main_down, Ordering::Release);
                TOGGLE_PRESSES.store(self.presses, Ordering::Release);
                TOGGLE_LAST_EDGE_MS.store(self.last_edge_ms, Ordering::Release);
            }
        }

        let _restore = RestoreToggle {
            chords: std::array::from_fn(|index| TOGGLE_CHORDS[index].load(Ordering::Acquire)),
            main_down: TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            presses: TOGGLE_PRESSES.load(Ordering::Acquire),
            last_edge_ms: TOGGLE_LAST_EDGE_MS.load(Ordering::Acquire),
        };

        let binding = crate::shell::key_binding::parse_binding("f7,mouse4").expect("two keys");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        for (slot, value) in TOGGLE_CHORDS.iter().zip(packed) {
            slot.store(value, Ordering::Release);
        }
        TOGGLE_MAIN_DOWN.store(0, Ordering::Release);
        TOGGLE_PRESSES.store(0, Ordering::Release);
        TRIGGER_CLOCK_ORIGIN.get_or_init(Instant::now);
        // Stamp 0 is "no edge" (`edge_ago`); wait out the run's first millisecond so the edge
        // below gets a non-zero stamp.
        while this_runs_ms() == 0 {
            std::thread::sleep(std::time::Duration::from_millis(1));
        }

        // Keyboard hook edge rule: F7 down counts once, a held repeat counts nothing, release
        // clears the latch.
        assert!(note_toggle_edge(0x76, true), "f7 down is a toggle");
        assert_eq!(TOGGLE_PRESSES.load(Ordering::Acquire), 1);
        assert_ne!(
            TOGGLE_LAST_EDGE_MS.load(Ordering::Acquire),
            0,
            "the hook's edge is stamped so the resync knows when it was last seen"
        );
        assert!(
            !note_toggle_edge(0x76, true),
            "holding the key is one toggle, not another press"
        );
        assert_eq!(TOGGLE_PRESSES.load(Ordering::Acquire), 1);
        assert!(!note_toggle_edge(0x76, false), "a release counts nothing");
        assert_eq!(
            TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            0,
            "and lets the latch go"
        );

        // Mouse buttons never reach the keyboard hook: the mouse hook's call counts mouse4 through
        // the same latch, once per press.
        note_toggle_mouse_button(0x05, true);
        assert_eq!(
            TOGGLE_PRESSES.load(Ordering::Acquire),
            2,
            "mouse4 down counts a toggle through the mouse hook"
        );
        note_toggle_mouse_button(0x05, true);
        assert_eq!(
            TOGGLE_PRESSES.load(Ordering::Acquire),
            2,
            "holding the button is one toggle"
        );
        note_toggle_mouse_button(0x05, false);
        assert_eq!(
            TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            0,
            "releasing the button lets its latch go"
        );

        // Missed release: the bit stands; a resync right after a hook-seen edge keeps it (edge
        // younger than `A_LATCH_RESYNCS_AFTER_MS` wins over the poll).
        note_toggle_mouse_button(0x05, true);
        assert_eq!(TOGGLE_MAIN_DOWN.load(Ordering::Acquire), 0b10);
        resync_toggle_main_down();
        assert_eq!(
            TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            0b10,
            "an edge the hook has just seen stands whatever the poll says"
        );

        // After quiet (stamp reset to 0 = no edge) and poll-up, resync clears the standing bit; the
        // next press is a first press again.
        TOGGLE_LAST_EDGE_MS.store(0, Ordering::Release);
        resync_toggle_main_down();
        assert_eq!(
            TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            0,
            "a release the hook was never given is let go by the resync"
        );
        assert!(
            note_toggle_edge(0x76, true),
            "the next press after the resync counts as a press again"
        );
        assert_eq!(TOGGLE_PRESSES.load(Ordering::Acquire), 4);

        // `pin_main_down_bits_to_resync`'s quiet bound is `A_LATCH_RESYNCS_AFTER_MS`: inside it a
        // bit stands, at it poll-up clears and poll-down keeps.
        let standing = 0b1;
        assert_eq!(
            pin_main_down_bits_to_resync(
                standing,
                &TOGGLE_CHORDS,
                Some(A_LATCH_RESYNCS_AFTER_MS - 1),
                |_| false,
            ),
            0,
            "an edge the hook saw inside the quiet period stands"
        );
        assert_eq!(
            pin_main_down_bits_to_resync(
                standing,
                &TOGGLE_CHORDS,
                Some(A_LATCH_RESYNCS_AFTER_MS),
                |_| false,
            ),
            standing,
            "quiet hook, poll up: the bit is let go"
        );
        assert_eq!(
            pin_main_down_bits_to_resync(
                standing,
                &TOGGLE_CHORDS,
                Some(A_LATCH_RESYNCS_AFTER_MS),
                |_| true,
            ),
            0,
            "a hand still on the key polls down and keeps its bit"
        );
    }

    #[test]
    fn a_trigger_read_is_cached_until_a_keyboard_edge_or_the_resync_quiet() {
        let seq = 10u64;
        let now = 1_000u64;
        assert!(
            !trigger_read_is_due(seq, now - A_LATCH_RESYNCS_AFTER_MS + 1, seq, now),
            "no edge and inside the quiet: the cached trigger answer stands"
        );
        assert!(
            trigger_read_is_due(seq, now - A_LATCH_RESYNCS_AFTER_MS, seq, now),
            "the quiet bound sends the read back to the keyboard"
        );
        assert!(
            trigger_read_is_due(seq + 1, now, seq, now),
            "a new keyboard edge sends the read back to the keyboard"
        );
        assert!(
            trigger_read_is_due(u64::MAX, now, seq, now),
            "a read that has not happened yet is always due"
        );
    }

    #[test]
    fn multi_key_trigger_chord_does_not_latch_without_companion_modifiers() {
        let packed = crate::shell::key_binding::packed_binding(
            &crate::shell::key_binding::parse_binding("ctrl+alt").expect("valid chord"),
        );
        let table: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = AtomicU32::new(0);

        // Alt is the main key (last token); pressing it alone latches its bit even with companion
        // Ctrl up.
        note_trigger_edge(&table, &down, 0x12, true);
        assert_eq!(down.load(Ordering::Acquire), 0b1);
        assert!(
            !latch_holds_a_trigger_chord_with(&table, down.load(Ordering::Acquire), |_| false),
            "ctrl+alt must not report latched when ctrl is not held"
        );
        assert!(
            latch_holds_a_trigger_chord_with(&table, down.load(Ordering::Acquire), |vk| vk == 0x11),
            "ctrl+alt reports latched when companion ctrl is held"
        );
    }

    #[test]
    fn let_the_document_have_the_key_clears_trigger_main_down_on_keyup() {
        let packed = crate::shell::key_binding::packed_binding(
            &crate::shell::key_binding::parse_binding("alt").expect("valid trigger"),
        );
        let prev_slot0 = TRIGGER_CHORDS[0].swap(packed[0], Ordering::AcqRel);
        let prev_down = TRIGGER_MAIN_DOWN.swap(0b1, Ordering::AcqRel);

        // `let_the_document_have_the_key` ignores key-down; `WM_KEYUP`/`WM_SYSKEYUP` clear the
        // trigger latch.
        let_the_document_have_the_key(0x12, WM_KEYDOWN);
        assert_eq!(TRIGGER_MAIN_DOWN.load(Ordering::Acquire) & 0b1, 0b1);

        let_the_document_have_the_key(0x12, WM_SYSKEYUP);
        assert_eq!(
            TRIGGER_MAIN_DOWN.load(Ordering::Acquire) & 0b1,
            0,
            "WM_SYSKEYUP in document must clear TRIGGER_MAIN_DOWN"
        );

        TRIGGER_MAIN_DOWN.store(0b1, Ordering::Release);
        let_the_document_have_the_key(0x12, WM_KEYUP);
        assert_eq!(
            TRIGGER_MAIN_DOWN.load(Ordering::Acquire) & 0b1,
            0,
            "WM_KEYUP in document must clear TRIGGER_MAIN_DOWN"
        );

        TRIGGER_CHORDS[0].store(prev_slot0, Ordering::Release);
        TRIGGER_MAIN_DOWN.store(prev_down, Ordering::Release);
    }

    /// `pin_shortcut_is_the_pins_in_a_document` is `prioritize_shortcuts && pin_is_up &&
    /// bound_as_a_pin_key`: `Prioritize Shortcuts` reclaims only the pin key from a document's
    /// page while a pin stands.
    #[test]
    fn a_documents_pin_key_belongs_to_the_pin_only_where_prioritized() {
        assert!(
            pin_shortcut_is_the_pins_in_a_document(true, true, true),
            "a pin standing, Prioritize Shortcuts on and the key bound as the pin key: the pin's"
        );
        assert!(
            !pin_shortcut_is_the_pins_in_a_document(false, true, true),
            "with Prioritize Shortcuts off the page keeps the key it scrolls with"
        );
        assert!(
            !pin_shortcut_is_the_pins_in_a_document(true, false, true),
            "and with no pin standing there is no pin key to be the pin's"
        );
        assert!(
            !pin_shortcut_is_the_pins_in_a_document(true, true, false),
            "a key that is not one of the pin key's main keys is never the pin's"
        );
    }

    #[test]
    fn focused_pin_command_takes_precedence_over_pin_key_press_count() {
        // Space (0x20) is the default pin_key's keyboard alternative (`DEFAULT_PIN_KEY =
        // "mouse3,space"`) and maps to `PIN_COMMAND_TOGGLE_PLAYBACK` (3).
        assert!(pin_key_command(0x20).is_some());
        assert!(
            !should_count_pin_press(true, true),
            "focused pin owns Space toggle command; must not also fire note_a_pin_press"
        );
        assert!(
            should_count_pin_press(false, true),
            "unfocused pin (Explorer in front) counts Space as pin_key press"
        );
        assert!(
            should_count_pin_press(true, false),
            "custom pin_key not in PIN_KEY_COMMANDS still counts"
        );
    }
}
