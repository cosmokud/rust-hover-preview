//! System-wide keyboard watcher for the pin key, and for the keys a standing pin answers.
//!
//! A low-level keyboard hook counts the pin key wherever the pointer happens to be,
//! and publishes a monotonic press counter the preview loop consumes, exactly as
//! the wheel watcher beside it publishes wheel ticks. That key is never swallowed:
//! `Space` is Explorer's own, and what the loop does with the count is its business
//! (see `PIN_PRESSES`). Only the key that puts a pin up, and the one that brings a
//! collapsed one back, is answered here.
//!
//! The keys a pin already up answers — the arrows, `Esc`, `Space`, `T` — used to arrive as
//! messages to the pin's own window, and are answered here as well, and *are* swallowed. That is a
//! reversal of the rule above, and it is deliberate. The pin's window eats all four whenever it
//! holds the caret (`WM_KEYDOWN` returns without reaching `DefWindowProcW`), so swallowing them
//! costs a key nothing; what it buys is that they still work when it does not hold the caret, and
//! a pinned video is exactly when that happens. Stepping to the next file begins a new player
//! (`restart_pinned_player`), that player's window exists for a moment before
//! `WS_EX_NOACTIVATE` is applied to it (`apply_noactivate_to_hwnd`), and if it takes the caret in
//! that window the arrows stop being navigation and become FFmpeg's own: left and right seek by
//! ten seconds, up and down by a minute, and a user pressing "next file" twice gets a film
//! scrubbing back and forth over itself instead. The swallow is what stops FFmpeg ever seeing
//! them.
//!
//! It is gated on the caret being in one of *this pin's* two windows, so a key typed into whatever
//! is behind the pin is still that window's key — the hook is not a global remap, and a pin up
//! over Explorer does not steal the arrows from Explorer.
//!
//! **A find bar is the one state in which none of that happens.** A bar floats over a pinned page and
//! the query it holds is a text field, and a field's characters are the `WM_CHAR` that
//! `TranslateMessage` makes *after* every low-level hook has returned: a `Space` or a `T` swallowed
//! here is a character the query can never hold. So while a bar is up over the focused pin, that
//! pin's keys are not taken at all — nothing is counted and nothing swallowed, and the pin's own
//! window answers them, which is where the bar's one key table lives (see `PIN_FIND_BAR_UP` and
//! `text_find::key_edit_with`).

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

/// The chords the pin key is bound to, packed as `key_binding` packs them, or zero
/// when nothing is watched. Read by the hook instead of a lock, which it may not take.
static PIN_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// Whether `Pin Mode → Shortcuts → Prioritize Shortcuts` is on, as `refresh` last read the
/// configuration: the pin key is the pin's own in a document's window too, where the hook would
/// otherwise stand down and let the page have its Space (see `key_hook_proc`).
///
/// It is an atomic rather than a read of `CONFIG` because a low-level hook may not take a lock,
/// and it is kept here rather than in `app::seam` because only this process's hook reads it.
static PIN_SHORTCUTS_PRIORITIZE: AtomicBool = AtomicBool::new(false);

/// The chord the preview shortcut is bound to, packed the same way and read by the hook
/// for the same reason. A mouse button bound here is counted from the mouse hook beside the
/// keyboard one (see `note_toggle_mouse_button`), because a button never reaches the keyboard
/// hook.
static TOGGLE_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// The chords the trigger key is bound to, packed the same way, and the hook's own latch of
/// whether each one's main key is down — a bit per slot, as the pin key's is.
///
/// **The trigger key is read by two hands because one of them can be taken away.** The tick's own
/// read is `GetAsyncKeyState`, which asks the keyboard state Windows keeps, and a program between
/// the keyboard and the desktop — AutoHotkey, PowerToys' Keyboard Manager, a vendor driver — can
/// swallow or re-send an `Alt` so that the state never says what the hand is doing. This hook already
/// sees the same keys on their way past, so it latches the edges it does see, and what the tick reads
/// is the latch **or** the poll: an edge either hand missed is the other hand's to answer.
static TRIGGER_CHORDS: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
    [const { AtomicU64::new(0) }; crate::shell::key_binding::MAX_ALTERNATIVES];

/// The trigger chords' main keys, a bit per slot, as the hook last saw them.
static TRIGGER_MAIN_DOWN: AtomicU32 = AtomicU32::new(0);

/// **Two clocks would be one too many.** `refresh` starts this one, so the callback only reads a
/// number and no clock is ever made on the hook's path.
static TRIGGER_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

static TRIGGER_CLOCK_ORIGIN: OnceLock<Instant> = OnceLock::new();

/// The pin chords' own edge stamp, beside the trigger's: the tick's resync of a pin main
/// key left marked down (see `resync_pin_main_down`) is asked only once the hook has been
/// quiet about the pin key long enough for a missed release to be a release.
static PIN_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

/// The toggle chords' own edge stamp, beside the pin's: the tick's resync of a toggle main
/// key left marked down (see `resync_toggle_main_down`) is asked only once the hook has
/// been quiet about the toggle key long enough for a missed release to be a release.
static TOGGLE_LAST_EDGE_MS: AtomicU64 = AtomicU64::new(0);

/// Every keyboard edge the hook has seen, counted once for each `WM_KEYDOWN`,
/// `WM_SYSKEYDOWN`, `WM_KEYUP` or `WM_SYSKEYUP` in any window. The Explorer hook's polling
/// caches read it to tell a tick with keyboard activity from one that can reuse its last
/// read (see `key_hook_proc`).
static KEYBOARD_EDGE_SEQ: AtomicU64 = AtomicU64::new(0);

/// The keyboard edge count the hook has reached so far this run (see `KEYBOARD_EDGE_SEQ`).
pub(crate) fn keyboard_edge_seq() -> u64 {
    KEYBOARD_EDGE_SEQ.load(Ordering::Acquire)
}

/// The last trigger read the tick made: the keyboard-edge count it was taken at, when it was
/// taken (this run's milliseconds), and the answer. The tick reads the trigger key on the same
/// gate as the Explorer hook's keyboard polls — a new keyboard edge or the fallback resync —
/// so an idle desktop spends no `GetAsyncKeyState` on the trigger key at all (see
/// `trigger_is_held`).
static TRIGGER_READ_SEQ: AtomicU64 = AtomicU64::new(u64::MAX);
static TRIGGER_READ_AT_MS: AtomicU64 = AtomicU64::new(0);
static TRIGGER_READ_DOWN: AtomicBool = AtomicBool::new(false);

/// **A latch nobody lets go of is a preview nobody gets.** A key released while another program had
/// the foreground, or a hook the OS removed without saying so, leaves a bit standing with nothing
/// holding it, and the trigger key would hold every preview back for the rest of the run. So a bit
/// the hook has not touched for this long is checked against the poll: a key the poll says is down
/// is a hand still on it, and one it says is not is a latch nobody let go of.
const A_LATCH_RESYNCS_AFTER_MS: u64 = 200;

/// Pin-key presses, the preview shortcut's own count beside it, and whether each chord's main key is
/// held — a bit per `PIN_CHORDS` slot, which is what tells a press from a repeat.
///
/// All three are counted here and read on the other side, so they are published in `app::seam` and these
/// are the names they are counted by. The pin key's own down bits are kept once for the run, because a
/// hand is one hand; its presses are counted in every block a viewer stands in, because what a press
/// means is each window's own (see `note_a_pin_press`).
pub(crate) use crate::app::seam::PIN_MAIN_DOWN;
pub(crate) use crate::app::seam::TOGGLE_PRESSES;

/// The same bits for the preview shortcut's own chords.
static TOGGLE_MAIN_DOWN: AtomicU32 = AtomicU32::new(0);

/// One edge of the preview shortcut against its table, counted wherever the key is pressed.
///
/// The shortcut is global: the switch it throws is the run's, not Explorer's, and a press that
/// only counted in Explorer read as broken with a pin focused, on the desktop, or in any other
/// program. It is still never swallowed — the program in front gets its own key beside the
/// count — and a held key is one press, by the edge rule `note_key_edge` keeps.
///
/// A key nothing in the table names is answered on the table's own fast path, before any
/// companion is read: this runs on every keystroke and every middle or extra button edge of
/// the desktop. Every edge of a named main key is stamped, which is what tells
/// `resync_toggle_main_down` whether the hook has been quiet about the shortcut long enough
/// for a missed release to be a release.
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

/// Let go of the edges a key had left down before the caret went into a document.
///
/// **A release a document is sent is a release this hook never sees**, and a main key left marked down
/// is a pin key that counts nothing the next time it is pressed where we do see it: the same loss
/// `pin_toggle_held_after` answers for the toggle's own flag. Nothing here counts anything — a release
/// never does (see `the_pin_answers_key`).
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

    // And the pin's own play/pause flag, which the caret's loss is the only release of (see
    // `pin_toggle_held_after`).
    PIN_KEY_DOWN.store(false, Ordering::Release);
    PIN_RETURN_DOWN.store(false, Ordering::Release);
}

/// The keys a standing pin answers, as the commands they mean, and the two questions asked of that
/// table — which command a virtual key is, and whether a message about one is a message the pin's own
/// window would act on.
///
/// All three are published in `app::seam`, because the pin's own window procedure reads them too and the
/// two sides have to agree about the table (see `PIN_KEY_COMMANDS` there). The order of the arms is the
/// order of the pin's own commands, and the two must be kept in step: a key listed in one and not the
/// other is a key this app acts on and also passes on, which is a double action rather than a missing
/// one.
pub(crate) use crate::app::seam::{pin_key_command, pin_key_message_acts};
#[cfg(test)]
use crate::app::seam::{PIN_COMMAND_COUNT, PIN_KEY_COMMANDS};

/// The command that means `PinCommand::TogglePlayback`, which is the one row of `PIN_KEY_COMMANDS` whose
/// repeats are not commands.
///
/// It is the pin's own arrangement (`pinned_key_down_command`), and it is the whole of what the flag
/// beside it is for: a Space is a toggle, so a hand resting on it would otherwise leave a film flickering
/// between playing and held at Windows' repeat rate, while a held arrow is a hand walking the folder and a
/// held `T` is a hand asking for the next track.
const PIN_COMMAND_TOGGLE_PLAYBACK: usize = 3;

/// The command that means `PinCommand::PlayRow`, the second row whose repeats are not commands.
///
/// A `Return` held down asks for its row again and again to no end, and where the band has no
/// pick it is the open key (`pin_open_key`): a held one would hand the file over at the repeat
/// rate, in a detached window that stays up for the asking without limit. The pin's own window
/// answers its repeats the same way (see `pinned_key_down_command`).
const PIN_COMMAND_PLAY_ROW: usize = 12;

/// Whether one of the two is held, which is what tells a press from a repeat.
///
/// One flag per suppressed key rather than one per key of `PIN_KEY_COMMANDS`, because the pin's
/// own arrangement answers every repeat of every one of them but these two — so a flag per key
/// would be a flag nothing reads.
static PIN_KEY_DOWN: AtomicBool = AtomicBool::new(false);
static PIN_RETURN_DOWN: AtomicBool = AtomicBool::new(false);

/// The flag a suppressed command's held state stands in, or `None` for a command whose repeats
/// are commands.
fn pin_suppressed_down_flag(command: u8) -> Option<&'static AtomicBool> {
    if command as usize == PIN_COMMAND_TOGGLE_PLAYBACK {
        Some(&PIN_KEY_DOWN)
    } else if command as usize == PIN_COMMAND_PLAY_ROW {
        Some(&PIN_RETURN_DOWN)
    } else {
        None
    }
}

/// Whether a key pressed inside a document's own window is the pin's rather than the page's: a pin
/// standing, `Prioritize Shortcuts` on, and the key one of the pin key's main keys.
///
/// The hook stands down for a document's window because the page is worked in — its search box, its
/// caret and its own keys — and the one key `Prioritize Shortcuts` takes back from it is the pin
/// key bound to the keyboard (see `key_hook_proc`).
fn pin_shortcut_is_the_pins_in_a_document(
    prioritize_shortcuts: bool,
    pin_is_up: bool,
    bound_as_a_pin_key: bool,
) -> bool {
    prioritize_shortcuts && pin_is_up && bound_as_a_pin_key
}

/// Whether a key-down is a command, from the command it means and whether that key was already
/// held when it arrived.
///
/// The pin's own arrangement and not this hook's: every repeat of every key of
/// `PIN_KEY_COMMANDS` is a command but the toggle's and the play-row's, because a Space is a
/// play/pause and a hand resting on it would otherwise leave a film flickering between playing
/// and held, while a held arrow is a hand walking the folder (see `pinned_key_down_command`).
///
/// A suppressed key's flag is only read for that key, because a flag read for an arrow would be
/// a flag a left press cleared out from under a Space that was still down.
fn pin_key_press_is_a_command(command: u8, was_down: bool) -> bool {
    pin_suppressed_down_flag(command).is_none() || !was_down
}

/// What a Win chord makes of one of the pin's arrows, while a pin's window is the window the user is in.
///
/// **A Win chord is the Shell's and this pin's, and never the key table's.** `Win`+`Down` is the pin's own
/// minimize, `Win`+`Shift`+`Left`/`Right` is the window carried whole to the display on that side — a move
/// this app makes itself, because a repaint puts the window back at the box the pin remembers and a move
/// the Shell made would be undone by the next frame (see `carried_pin_box`) — and every other arrow under
/// `Win` is swallowed and counted by nothing: a `Win`+`Up` left to the Shell maximizes a window whose box
/// the pin owns, and one passed on walks a listing behind a pin nobody is in.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum PinWinChord {
    /// The pin's own minimize, into the place `Pin Mode → Minimize to` names (see `PinCommand::Minimize`).
    Minimize,
    /// The window carried to the display left of the one it stands on (see `PinCommand::MoveToDisplay`).
    MoveLeft,
    /// The same, to the right.
    MoveRight,
    /// Swallowed and counted by nothing: an arrangement of the Shell's that a pin has no answer to.
    Swallowed,
}

impl PinWinChord {
    /// The counter this chord is counted in, in the order `app::seam::PIN_WIN_CHORDS` lists them, or
    /// `None` for one the loop has nothing to act on.
    fn counted(self) -> Option<u8> {
        match self {
            Self::Minimize => Some(0),
            Self::MoveLeft => Some(1),
            Self::MoveRight => Some(2),
            Self::Swallowed => None,
        }
    }
}

/// What a Win chord makes of one virtual key, from whether a Win key and a Shift key are held with it.
///
/// The four arrows and nothing else. Every other key of `PIN_KEY_COMMANDS` is a chord the Shell answers on
/// its own and this app has no business taking: `Win`+`Space` is the keyboard layout's, `Win`+`T` the
/// taskbar's, and `Win`+`Esc` the magnifier's.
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
        // `Win`+`Up` maximizes and `Win`+`Left`/`Right` snaps, while `Win`+`Shift`+`Up`/`Down` stretches
        // and restores a height: all four of them arrangements of a box the pin owns, and none of them a
        // walk of the folder.
        _ => PinWinChord::Swallowed,
    })
}

/// Whether a Win chord takes this key away from the pin's own window too, given whether a Win key is held:
/// the same four arrows `pin_win_chord` names, whichever way Shift is held with them.
///
/// Asked by the pin's own window procedure, which is the other side of the rule: the hook swallows these
/// wherever it stands, and the window answers nothing for one where the hook stood down (see
/// `pinned_key_message_command`).
pub(crate) fn a_win_chord_takes(vk: i32, win_down: bool) -> bool {
    pin_win_chord(vk, win_down, false).is_some()
}

/// What the hook does with one message about a key of `PIN_KEY_COMMANDS`, once the caret is known to
/// be in one of the pin's two windows.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum PinKeyAnswer {
    /// Let through to the window the caret is in, counting nothing.
    PassedOn,
    /// Swallowed, and counted as one press of this command.
    Command(u8),
    /// Swallowed and counted by nothing: a chord the pin's own window throws away, or a release that
    /// lets a held key go.
    Swallowed,
}

/// What the pin does with one message about a key of its own, asked once so that the callback below
/// is the only place the answer is acted on.
///
/// **A text field that is up answers `PassedOn` to every message, the key that holds a film included.**
/// The fields are text fields, their characters arrive as `WM_CHAR`, and `TranslateMessage` only
/// makes one from a key-down nothing swallowed: a `Space` or a `T` taken here is a query that can
/// hold neither (see `PIN_FIND_BAR_UP` and `PIN_PLAYLIST_SEARCH_UP`). Everything else is the arrangement
/// it always was — a key the pin answers is counted and swallowed, a chord and a release are swallowed
/// and counted by nothing (see `pin_key_message_acts` and `pin_key_press_is_a_command`).
///
/// `field_up` is either field: the find bar over a pinned page, or the playlist band's search.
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

/// What the flag saying the pin's own play/pause key is held stands once one message about one of
/// the pin's keys has been read, from what it stood before.
///
/// **The caret's loss is the release this hook will never see, and it is the only thing that clears
/// a flag the caret took with it.** The flag is read and written where the caret is this pin's, so a
/// Space let go of over the window behind — where a user types, where they rename a file — is
/// delivered to that window and never arrives here. Left standing, the flag says a Space nobody is
/// holding is down, and every Space pressed over the pin afterwards is swallowed as its repeat: the
/// film could not be held or let go of from the keyboard until the key was pressed and released
/// where the hook could see both halves again. So a caret that is not this pin's lets the flag go,
/// and the next Space over the pin is a press.
///
/// A Space genuinely still held while the caret is taken elsewhere is the price, and it is the
/// cheaper one: the user got there with the mouse while the key was down, and the cost of that is at
/// most one Space answered where a held one was expected.
fn pin_toggle_held_after(
    command: u8,
    message: u32,
    owns_caret: bool,
    toggle_was_down: bool,
) -> bool {
    // The flag is a suppressed key's own (see `pin_key_press_is_a_command`), so a message about
    // any other key of the table says nothing about it — whether or not this hook took the key.
    // The play-row's flag is this one's twin for `Return`, answered the same way.
    if pin_suppressed_down_flag(command).is_none() {
        return toggle_was_down;
    }

    if !owns_caret {
        return false;
    }

    // A release is the only message the caret's own window lets go of the flag on, and a key-down is
    // the only one that puts it down: the class this hook acts on at all is one class, so there is
    // nothing else to answer here.
    match message {
        WM_KEYDOWN => true,
        WM_KEYUP => false,
        _ => toggle_was_down,
    }
}

/// Whether a caret in one of this pin's own windows, which is the only place these keys are taken.
///
/// **It is also the whole of who owns them, and the hook is the owner: there is one answer to a
/// press rather than two.** A press taken here is swallowed, so it never becomes a message and the
/// pin's own window procedure never sees it — a swallowed key is not also a key
/// `pinned_key_down_command` maps. A press the caret is elsewhere for is passed on, and neither
/// side sees it either: Windows routes it to whatever is in front of the pin, which is a window of
/// its own. The tick does not reclaim it — the loop drains the counters this fills and acts on what
/// it finds (see `take_pin_key_presses`), which is the same press's *continuation* rather than a
/// second owner of it: nothing here counts a press and nothing there re-counts one, so there is no
/// tick that can answer a key the hook already answered.
///
/// Which of the two answers a press is decided by where the caret is, rather than by which arrived
/// first, and that is the whole of what makes the swallow safe rather than a double action. The pin's
/// own procedure is kept because it is the same five answers read from a message's `wParam` instead
/// of from this file's numbers, and because a pin holding the caret answers its keys without asking
/// a thread of another kind; it is shadowed for every key `PIN_KEY_COMMANDS` names, since a caret
/// in that window is a caret this file has already swallowed.
///
/// The pin's own window is what decides it: a zero owner means there is no pin, and a pin that has
/// just been closed has not been told that yet, so the answer has to be no for a tick after the
/// window has gone. The video handle cannot stand on its own, because it outlives the pin by a
/// tick — a player this app retired keeps its handle for the length of the hold that lets its
/// window be replaced (see `retire_replaced_player`) — and a stale video handle with no pin behind
/// it is a window of FFmpeg's that this app has no business taking keys from.
fn pin_owns_caret(owner: u64, video: u64, foreground: u64) -> bool {
    owner != 0 && foreground != 0 && (foreground == owner || (video != 0 && foreground == video))
}

/// The same question asked of the published handles rather than of numbers: whether the pin is the
/// window the user is in right now — or whether no pin is up at all.
///
/// Zero for both handles is the answer that is not a pin's: what is on screen is a hover preview,
/// which is put up under the pointer and stands in front of everything, so there is no window of
/// anybody else's for a key or a wheel notch to be taken from. A pin is the opposite — it can be
/// sitting behind another program, which is what `Pin Mode → Always on Top` off means — and while
/// the user is in that program, what arrives there is that program's, not the pin's.
///
/// It is the wheel hook's question as well as the keyboard hook's, which is why it is answered here
/// rather than beside either of them: both run inside a low-level callback, and what neither may do
/// there is walk the desktop to ask.
///
/// **It is asked of one block**, because it is asked once a box: a notch turned in a box one viewer
/// published is that viewer's window's, and the pin it is about is the pin of that window (see
/// `PublishedRegion::the_block_over`).
pub(crate) fn pin_owns_foreground(block: &'static crate::app::seam::ViewerFacts) -> bool {
    let (owner, video) = crate::app::seam::the_windows_of_the_pin(block);
    if owner == 0 {
        return true;
    }

    // A pin that is Always On Top is the window the pointer is in wherever the keyboard is: it
    // stands over every other window, so the box the preview published is the box on screen and
    // a notch turned in it is the pin's own (see `Pin Mode → Always on Top`). Without this the
    // setting's own name was a lie for the wheel — the pin hovered, was seen, and was not
    // scrolled until the user clicked it, which is a click a topmost window never needed.
    if crate::app::seam::the_pin_stands_over_everything(block) {
        return true;
    }

    // Safety: asks Windows which window is in front. It is a handle looked up, not a pointer
    // dereferenced, and it cannot fail.
    let foreground = unsafe { GetForegroundWindow().0 as u64 };
    pin_owns_caret(owner, video, foreground)
}

/// Thread running the hook's message pump, published so shutdown can wake it.
static KEY_THREAD: super::hook_thread::HookThread = super::hook_thread::HookThread::new();

/// The virtual key a configured name stands for, or `None` for a name no key of
/// this app's is spelled like.
///
/// The spelling is the one `config.ini` and the tray write: a named key, a single
/// letter or digit, or `f1` through `f24`, in any case. Left and right variants of
/// the modifiers are their own names, so a user can bind the right Alt and keep the
/// left one for the trigger.
pub(crate) fn key_to_vk(key: &str) -> Option<i32> {
    let key = key.trim().to_ascii_lowercase();
    // An underscore is the same name spelled two ways: `page_down` beside `pagedown`.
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

/// Bind the hook to what the configuration currently says: the pin key where the
/// feature is on and the name is one a key is spelled like, and nothing at all
/// otherwise. Called as the app starts, by the config watcher after a reload, and
/// by the tray's own toggle — a low-level hook may not take a lock, so what it
/// reads is this number rather than the configuration itself.
pub(crate) fn refresh() {
    // A poisoned `CONFIG` is another thread's panic, not a missing configuration: reading the
    // bindings out of it with `into_inner` — the recovery the rest of the app reads `CONFIG`
    // through — keeps the pin and toggle chords bound to what the file says, where refusing the
    // lock bound nothing at all and the toggle key read as dead until the next refresh.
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
        // A trigger key switched off binds nothing, exactly as the pin key does when its feature
        // is off: a key the user turned off holds nothing back, and the tick's own switch asks
        // the setting again before it reads this (see `explorer_hook::main_loop`).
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

/// Put a packed binding into the table the hook reads, clearing the down bits when a key
/// changed under a held key: the release of the old one is never seen once the watch has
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

/// Where one counted press of a chord lands.
///
/// The pin key's is every window's to act on — it raises a pin at the hover's viewer and brings a bubble
/// back at the pin's — while the preview shortcut's is the run's, because a count in every block would be
/// the setting flipped once by each preview loop standing (see `PIN_PRESSES` and `TOGGLE_PRESSES`).
#[derive(Clone, Copy)]
enum Presses<'a> {
    Once(&'a AtomicU32),
    /// A pin-key press counted in every standing block, with the hook's press-time snapshot
    /// (see `app::seam::note_a_pin_press_at`).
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

/// Whether the pin key's chords are bound in this process: the number the hooks read rather than the
/// configuration, and the one a run says out loud at start-up. A process that never ran `refresh` binds
/// nothing, and counts no press of the mouse half of the key at all (see `refresh`, and
/// `wheel_input::spawn_wheel_watcher` for the hook that lives where the mouse is counted).
pub(crate) fn pin_key_is_bound() -> bool {
    PIN_CHORDS
        .iter()
        .any(|slot| slot.load(Ordering::Acquire) != 0)
}

/// Count a mouse pin button's edge the way the keyboard hook counts a key's.
///
/// Called from the mouse hook, so it touches atomics only: no lock, no desktop call. `point` is the
/// press the mouse hook saw and `foreground_is_listing` whether a supported listing was in front at
/// that moment, both carried into the press snapshot (see `app::seam::note_a_pin_press_at`).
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
/// Called from the mouse hook for each middle and extra button edge, outside the gate the
/// pin key's own mouse half is counted behind: the preview shortcut is global, counted
/// wherever it is pressed — a document's window included — and it is never swallowed.
/// Called for a button no toggle chord names, this costs the chord table one read and
/// nothing else: no companion is asked and no desktop call is made.
pub(crate) fn note_toggle_mouse_button(vk: i32, down: bool) {
    if note_toggle_edge(vk, down) {
        crate::app::seam::wake_preview_loop();
    }
}

/// Whether a key of the pin's own is down right now — a mouse button it is bound to included.
///
/// **The press a pin is taken up by is a hand and not a clock.** Explorer answers a middle press on a
/// row by selecting that row and activating its window, and when that activation is dispatched is
/// Explorer's business: it lands after this app's raise as often as before it. A band given back
/// before it is a pin put under the listing it was just taken up over, which is why the take-up asks
/// this of the hand rather than of a duration (see `pin_lifecycle::A_PRESS_BAND_IS_HELD_FOR`).
///
/// Record a main key's down or up edge against a chord table, answering whether it is a
/// press that was counted.
///
/// The count is gated by the caller rather than after the fact, and a press the gate refuses
/// still marks its key down, so a held key cannot turn into a press at the next edge — the latch
/// every chord table here keeps. The preview shortcut passes no gate at all now: it is counted
/// wherever it is pressed (see `note_toggle_edge`).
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

    // Marked down even when the companions are not held, so an out-of-order press cannot
    // turn a later repeat into a press (see `key_hook_proc`).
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

/// The `PIN_CHORDS` slots whose main key is `vk`, as one bit each.
fn pin_main_slots(vk: i32) -> u32 {
    main_slots_of(&PIN_CHORDS, vk)
}

/// The slots of any chord table whose main key is `vk`, as one bit each, read off the packed table
/// the hook maintains so that no callback has to take a lock.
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

/// Whether `vk` is the main key of any bound chord in `chords`.
fn chords_bind_main(chords: &[AtomicU64], vk: i32) -> bool {
    chords.iter().any(|slot| {
        let packed = slot.load(Ordering::Acquire);
        packed != 0 && crate::shell::key_binding::packed_main(packed) == vk
    })
}

/// Whether a mouse button is the main key of a pin chord bound right now.
///
/// **The mouse half of the pin key is read off the very table that counts it.** The explorer
/// hook's pick road asks this rather than the configuration, which a hook callback may not lock:
/// the middle press that takes a pin up is the pin key and not a click in the listing under it
/// (see `explorer_hook::input::a_press_is_a_pick_button`).
pub(crate) fn a_mouse_button_is_the_pin_key(vk: i32) -> bool {
    chords_bind_main(&PIN_CHORDS, vk)
}

/// Whether `vk` is a virtual key that walks a listing's selection or starts a
/// type-ahead pick in it: the arrows, Home/End/PageUp/PageDown, the number-row and
/// numpad digits, and the letters.
fn is_navigation_or_typeahead_virtual_key(vk: i32) -> bool {
    // 0x21..=0x28 are VK_PRIOR, VK_NEXT, VK_END, VK_HOME and the four arrows.
    matches!(vk, 0x21..=0x28 | 0x30..=0x39 | 0x60..=0x69 | 0x41..=0x5A)
}

/// Whether `vk` is a key that walks a listing's selection or starts a type-ahead pick in it, with
/// `Ctrl` or `Alt` making it a chord rather than navigation.
fn is_navigation_or_typeahead_key(vk: i32, ctrl_down: bool, alt_down: bool) -> bool {
    is_navigation_or_typeahead_virtual_key(vk) && !ctrl_down && !alt_down
}

/// Pure check of whether any latched trigger slot also has all companion modifiers held.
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

/// Whether any bound trigger chord's main key is latched down and its companions are held,
/// which is the hook's own half of the question `trigger_is_held` answers.
fn the_latch_holds_a_trigger_key() -> bool {
    latch_holds_a_trigger_chord_with(
        &TRIGGER_CHORDS,
        TRIGGER_MAIN_DOWN.load(Ordering::Acquire),
        crate::shell::key_binding::key_is_down,
    )
}

/// The other half: whether the poll says any trigger chord is held in full right now.
fn trigger_poll_is_down() -> bool {
    TRIGGER_CHORDS
        .iter()
        .any(|slot| crate::shell::key_binding::packed_held(slot.load(Ordering::Acquire)))
}

/// Latch a trigger chord's edge, and nothing else: no count, no swallow, no lock, no desktop call.
///
/// **The key still reaches Explorer.** The latch is cleared on the release rather than held until
/// the tick looks, and the tick's poll is the second half of the read for the edges this hook is
/// never given (see `trigger_is_held`).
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
    // Stamped whether the edge was a press or a release, because the stamp is what tells the read
    // whether this hook is still being given those edges at all.
    TRIGGER_LAST_EDGE_MS.store(this_runs_ms(), Ordering::Release);
    // **The hook's held-back wait wakes on the trigger edge rather than on its own sleep.**
    // Releasing the trigger key has to reach the Explorer hook's next tick at once, or a
    // held-back preview stays held for up to the half-second to one-second wait after the hand
    // is off it.
    crate::app::seam::wake_tray();
}

/// This run's milliseconds, for the edge stamp: `refresh` starts the clock, and the callback only
/// reads it, so no clock is created inside a hook.
fn this_runs_ms() -> u64 {
    TRIGGER_CLOCK_ORIGIN
        .get()
        .map_or(0, |origin| origin.elapsed().as_millis() as u64)
}

/// How long ago the hook last saw a trigger chord's edge, or `None` in a run that has seen none.
fn the_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&TRIGGER_LAST_EDGE_MS, now_ms)
}

/// How long ago the hook last saw a pin chord's edge, or `None` in a run that has seen none.
fn the_pin_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&PIN_LAST_EDGE_MS, now_ms)
}

/// How long ago the hook last saw a toggle chord's edge, or `None` in a run that has seen none.
fn the_toggle_hook_saw_an_edge_ago(now_ms: u64) -> Option<u64> {
    edge_ago(&TOGGLE_LAST_EDGE_MS, now_ms)
}

/// How long ago an edge stamp was last written, or `None` where it never was.
fn edge_ago(stamp: &AtomicU64, now_ms: u64) -> Option<u64> {
    match stamp.load(Ordering::Acquire) {
        0 => None,
        seen_at => Some(now_ms.saturating_sub(seen_at)),
    }
}

/// Stamp a pin chord edge — the hook's own clock, as the trigger's is stamped.
fn note_pin_edge() {
    PIN_LAST_EDGE_MS.store(this_runs_ms(), Ordering::Release);
}

/// The latched pin slots a poll the hook has been quiet about says are up: a main key's
/// bit left marked down by a release nobody was given.
///
/// The trigger latch's question (see `the_latch_still_stands`) asked per slot against the
/// pin's own table: the bit stands where the hook has seen an edge of the pin key
/// recently — a hand it watched arrive, whatever a remap program keeps the poll from
/// agreeing to — and is let go where the hook has been quiet long enough that the poll
/// is the only hand left to ask, and it says the key is up. A key still held polls down
/// and keeps its bit, repeats and all.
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

/// Let go of any pin main key the poll says is up and the hook has been quiet about.
///
/// **A release this hook is never given leaves its bit standing, and a standing bit reads
/// every later press of that key as a repeat** — the pin key counted nothing, on any
/// file, for the rest of the run, which is the trigger latch's own failure (see
/// `trigger_is_held`) at the pin key. The releases a document is sent are let go of
/// where they are sent (see `let_the_document_have_the_key`); one lost any other way — the
/// caret taken by a full viewer between the press and the release, the hook itself
/// removed and put back — is this tick's to answer, against the same poll and the same
/// quiet the trigger latch resyncs by. Asked of the Explorer hook's tick, beside the
/// trigger read it already makes there, so a bit is only ever cleared where the hook has
/// had its quiet: the next genuine press is then a first press again.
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

/// Let go of any toggle main key the poll says is up and the hook has been quiet about.
///
/// The pin key's own resync (see `resync_pin_main_down`) asked of the preview shortcut's
/// latch: a release neither hook was given leaves its bit standing, and every later press
/// of that key would read as a repeat and count nothing. A latch that is not standing is
/// answered without asking the keyboard state at all: nothing is read until a bit is set.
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

/// Whether a latched chord may still be read as held, from how long ago the hook last saw an edge
/// of a trigger chord and whether the poll says one is down.
///
/// A latch the hook touched recently is a hand it watched arrive, and the poll is not asked; one it
/// has not touched is either a hand resting on a key Windows is giving this hook no repeats of, or a
/// release the hook was never given — and only the poll can say which (see
/// `A_LATCH_RESYNCS_AFTER_MS`).
fn the_latch_still_stands(seen_ago: Option<u64>, poll_down: bool) -> bool {
    match seen_ago {
        Some(ago) => poll_down || ago < A_LATCH_RESYNCS_AFTER_MS,
        None => poll_down,
    }
}

/// Whether a cached trigger read is too old for the keyboard edge count: no read yet, a new
/// keyboard edge since it, or `A_LATCH_RESYNCS_AFTER_MS` of quiet, sends the read back to the
/// keyboard. The sentinel (`u64::MAX`) never matches, so the first read is always due.
fn trigger_read_is_due(last_seq: u64, last_at_ms: u64, seq: u64, now_ms: u64) -> bool {
    last_seq != seq || now_ms.saturating_sub(last_at_ms) >= A_LATCH_RESYNCS_AFTER_MS
}

/// Whether the trigger key is held right now: the hook's latch of the edge it saw, or the poll of
/// the keyboard state where it saw none.
///
/// **Both hands are asked because either can be denied the key.** A remap program between the
/// keyboard and the desktop can keep `GetAsyncKeyState` from ever agreeing that `Alt` is down, or
/// keep this hook from ever being given its release; the OR is what leaves the trigger key working
/// under the first and the resync under the second.
///
/// The resync is lazy — done inside this read — because the read is the only thing that can afford
/// it: a timer would be a thread kept for a comparison, and a lock is what a hook cannot take. The
/// poll is asked only once the hook has been quiet long enough for a latch to be suspect, so a tick
/// spent with the key up touches nothing but a number.
///
/// The read itself is cached on the keyboard edge count and the same 200 ms quiet: an idle tick
/// with no keyboard edge reuses the last answer instead of polling the trigger key again, and a
/// remap program that changes the key state with no hook edge is answered by the resync bound.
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

/// The uncached trigger question `trigger_is_held` asks when its gate opens (see there).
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

    // The latch outlived the hand that put it there — a release seen by nobody — so it is let go
    // here, and the tick's next read is the poll's own question rather than this one repeated.
    TRIGGER_MAIN_DOWN.store(0, Ordering::Release);
    trigger_poll_is_down()
}

/// Mark these chords' main keys down and answer whether none of them already was.
fn pin_first_press(slots: u32) -> bool {
    PIN_MAIN_DOWN.fetch_or(slots, Ordering::AcqRel) & slots == 0
}

/// Whether any of these chords has `vk` as its main key with its companions held.
fn pin_chord_matches(vk: i32, slots: u32) -> bool {
    PIN_CHORDS.iter().enumerate().any(|(index, slot)| {
        slots & (1u32 << index) != 0
            && crate::shell::key_binding::packed_press_matches(slot.load(Ordering::Acquire), vk)
    })
}

/// Focused pin owns `PIN_KEY_COMMANDS` (e.g. `Space` toggle) over `pin_key` press counting.
fn should_count_pin_press(pin_owns_caret: bool, is_pin_command: bool) -> bool {
    !pin_owns_caret || !is_pin_command
}

/// Starts the hook thread; `main` joins the returned handle after `request_stop`.
pub(crate) fn spawn_key_watcher() -> std::thread::JoinHandle<()> {
    KEY_THREAD.spawn(WH_KEYBOARD_LL, Some(key_hook_proc), "keyboard")
}

/// Wakes the hook thread's message pump so `main` can join it.
pub(crate) fn request_stop() {
    KEY_THREAD.request_stop()
}

/// The cursor point a pin-key press is counted at (see `app::seam::note_a_pin_press_at`).
fn current_cursor_point() -> (i32, i32) {
    let mut point = POINT::default();
    if unsafe { GetCursorPos(&mut point) }.is_ok() {
        (point.x, point.y)
    } else {
        (0, 0)
    }
}

/// Whether `foreground` is a supported listing, asked without a lock: the hook's half of the press
/// snapshot's foreground answer (see `app::seam::note_a_pin_press_at`).
fn foreground_is_a_listing(foreground: HWND) -> bool {
    !foreground.is_invalid() && crate::app::seam::a_listing_is_previewed(foreground)
}

pub(crate) unsafe extern "system" fn key_hook_proc(
    code: i32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // Keep this callback cheap: every keystroke on the desktop waits for it to
    // return, and a hook that answers too slowly is removed by Windows. It reads a
    // few numbers, touches a few atomics, and mostly passes the message on — the
    // pin key is a key another window is entitled to as much as this app is.
    if code != HC_ACTION as i32 {
        return CallNextHookEx(None, code, wparam, lparam);
    }

    let event = &*(lparam.0 as *const KBDLLHOOKSTRUCT);
    let vk = event.vkCode as i32;
    let message = wparam.0 as u32;

    // Every keyboard edge in any window is counted before the document check below, so both
    // paths advance the count the Explorer hook's keyboard polling caches gate on (see
    // `keyboard_edge_seq`).
    if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
        KEYBOARD_EDGE_SEQ.fetch_add(1, Ordering::Release);
        crate::app::seam::wake_the_hook_if_idle_backed_off();
    }

    // **A document's window is the document's.** While a pinned PDF's viewer — or Chromium's own
    // child of it, the search box included — is the window the user is typing in, nothing here is
    // claimed at all: no pin key, no key of the pin's table, no Win chord, nothing swallowed and
    // nothing counted. Our chrome claims input only on its own strips, and a document's window
    // is none of it (see `a_documents_window`). The preview shortcut is the one exception: it is
    // global, counted wherever it is pressed, here included (see `note_toggle_edge`).
    let foreground = GetForegroundWindow();
    if a_documents_window(foreground) {
        if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
            let down = matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN);
            if note_toggle_edge(vk, down) {
                crate::app::seam::wake_preview_loop();
            }

            // **`Prioritize Shortcuts` takes a Space from a document's page while a pin is up.**
            // The pin key is the pin's own wherever it is pressed, so a press that is the pin key
            // is counted as a pin press and swallowed before the page can scroll with it; the
            // release passes on, which is what lets `let_the_document_have_the_key` below clear
            // the latch. A press that is not the pin key's — plain Space where the pin key is
            // `ctrl+space` — is left to the page as it always was.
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
                // Not this key's chord (plain Space where the pin key is a chord): the latch is
                // marked down so a repeat is not counted as a press later, and the page has it.
                let _ = pin_first_press(main_slots);
            }
        }
        let_the_document_have_the_key(vk, message);
        return CallNextHookEx(None, code, wparam, lparam);
    }

    // The preview shortcut, counted wherever it is pressed (see `note_toggle_edge`). The key is
    // still passed on whatever happens: another program's F7 is that program's, and a press in
    // Explorer goes on to Explorer as well. A repeat is not a press.
    let main_slots = pin_main_slots(vk);
    if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP) {
        let down = matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN);
        if note_toggle_edge(vk, down) {
            crate::app::seam::wake_preview_loop();
        }

        // **A navigation key or a type-ahead character typed into a supported listing is the
        // keyboard driving the screen.** It is noted for the cold-pin road's keyboard-vs-mouse
        // question, and only while a listing is in front: typing in Notepad or Edge is nobody's
        // listing and must never steal Explorer's ownership of the screen. The pin key's own
        // main key is excluded: pressing it is a request for the pin, not a walk of the listing.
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

        // The trigger key's latch, which is a state rather than a press: nothing is counted and
        // nothing is swallowed here, and a key pressed in another program is latched too, because
        // what the tick asks is whether the hand is still on it (see `trigger_is_held`).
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
            // A held key repeats, and every repeat arrives as another key-down: what
            // makes one a press is that its main key was not already down (see
            // `PIN_MAIN_DOWN`). It is marked down even when its companions are not
            // held, so that a later repeat cannot turn a chord pressed in the wrong
            // order into a press.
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

    // A key a standing pin answers, taken here and passed on to nobody, but only while the caret is
    // in one of the pin's own two windows. The pin's window eats these itself, so the swallow costs
    // a key nothing there; FFmpeg's window does not eat them, and an arrow that reaches it is a
    // seek, which is the whole of what the swallow is for.
    if let Some(command) = command {
        let owns_caret = caret.is_some();

        // **A Win chord is answered before the key table, and differently.** It is a chord the pin has an
        // arrangement of its own for, or one the Shell would arrange a box the pin owns: nothing is counted
        // for it in the table's counters, the toggle's flag is not touched, and both halves of it are
        // swallowed — a release passed on is a key delivered to the window behind the pin (see
        // `pin_win_chord`). A chord's press is counted once per message, repeats included, because a held
        // `Win`+`Left` is as many displays over as a held arrow is a walk of the folder.
        //
        // A find bar does not stand this down, and it is the one gate the chord is answered before: a Win
        // chord is nobody's text field's, and the bar's own table would read the arrow as a caret move in a
        // query rather than as a window arrangement (see `the_pin_answers_key`).
        if let Some((caret, chord)) = caret.and_then(|caret| {
            pin_win_chord(vk, a_win_key_is_down(), the_shift_key_is_down())
                .map(|chord| (caret, chord))
        }) {
            // A Win chord arrives as a system key, and it is a press under both classes: the rule that
            // keeps chords out of the count is the pin's window's, which never sees this one (see
            // `pin_key_message_acts`).
            if matches!(message, WM_KEYDOWN | WM_SYSKEYDOWN) {
                if let Some(counted) = chord.counted() {
                    crate::app::seam::note_a_pin_win_chord(caret, counted);
                    crate::app::seam::wake_preview_loop();
                }
            }

            return LRESULT(1);
        }

        // The suppressed keys' flags are read and written once for the whole of this message,
        // and they are the flags and not the counter that need the caret asked of first: a Space
        // or a `Return` released over a window that is not this pin's is a release this hook is
        // never given (see `pin_toggle_held_after`).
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

        // A text field that is up is that window's own: a press is the field's there while another
        // window of the run has none.
        if let Some(caret) = caret {
            // The answer is one value because the gate that matters is the first arm: a key the pin
            // would have answered is passed on whole while either field is up, so its `WM_CHAR` can
            // exist at all (see `the_pin_answers_key`).
            match the_pin_answers_key(
                command,
                message,
                crate::app::seam::the_find_bar_is_up(caret)
                    || crate::app::seam::the_playlist_search_is_up(caret),
                toggle_was_down,
            ) {
                PinKeyAnswer::PassedOn => {}
                PinKeyAnswer::Command(counted) => {
                    // **`Space` where it is the pin key is the pin key's own press rather than the
                    // play/pause the same key is for a media pin.** It is counted under its own
                    // command so the loop answers the second press of the shortcut — closing the
                    // pin, unless the file's Space shortcut is left in charge — rather than always
                    // holding the film (see `PinCommand::PinKey` and `PIN_COMMAND_PIN_KEY`).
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
                    // The count is an atomic and nothing else, so the loop is woken for it: a press
                    // read at the end of a pinned static page's wait is 50 ms late, rounded up to
                    // the system timer's own 15.6 ms tick, and the caret is a mark the reader who
                    // pressed the key is watching for (see `wake_preview_loop`).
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

    /// **The latch is the hook's half of the trigger key and the poll is the other's.** A press the
    /// hook is shown stands until the hook is shown its release, and the stamp of when it was last
    /// shown an edge is what the tick reads to decide whether the poll gets to disagree with it.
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

    /// **A pin main bit left down by a release nobody gave the hook resyncs against the poll.**
    /// Standing, with the hook quiet and the poll saying the key is up, the bit is let go:
    /// the next press of the pin key is a first press again rather than a repeat counted
    /// nowhere. A hand still on the key polls down and keeps its bit, and a bit the hook
    /// has just seen an edge of stands whatever the poll says — a remap program between the
    /// keyboard and the desktop keeps the poll from agreeing the key is down is the
    /// trigger latch's own case (see `the_latch_still_stands`).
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

    /// **The mouse half of the pin key is read off the pin chords.** The explorer hook's pick
    /// road asks which press buttons are the pin key rather than reading the configuration, and
    /// a hook callback may not lock: `a_press_is_a_pick_button` is handed the bound buttons, and
    /// the one that took the pin up is not a click in the listing under it.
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

    /// **The middle and extra buttons are the pin key only while a chord binds them**, asked of
    /// the run's own table by the wheel hook before it counts a button as a mouse action (see
    /// `a_mouse_button_is_the_pin_key`).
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

    /// **Navigation and type-ahead keys are the keyboard walking a listing, and a chord with
    /// Ctrl or Alt is not**: only the plain arrows, Home/End/PageUp/PageDown, digits and letters
    /// count, so shortcuts and other keys never claim the keyboard moved last.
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

    /// The latch is a bit per slot against the packed table, main key only: the companions are the
    /// poll's question, so a chord pressed in the wrong order still latches its main key.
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

    /// The keys a standing pin answers, and the command each is read as, are the pin's own
    /// (`pinned_key_command`) rather than this file's own arrangement of them. A key in one list
    /// and not the other is a key this app acts on and also passes on, which is a double action
    /// rather than a missing one.
    #[test]
    fn the_keys_a_standing_pin_answers_are_the_keys_the_pin_window_answers() {
        // Every virtual key the hook reads as a command, in the command the pin's own window would
        // have given it, numbered as `hook_pin_key_command` numbers them over there.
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

        // A key this app does not answer is passed on untouched, or the hook would eat a letter of a
        // file the user is renaming in the window behind the pin.
        assert_eq!(pin_key_command(0x41), None, "VK_A is not this app's key");
        assert_eq!(
            pin_key_command(0x0D),
            Some(12),
            "VK_RETURN plays the row a sound's band has picked"
        );

        // Every command the table names has a counter counted into it, because a command counted
        // into a counter that was never reserved for it is a command acted on at random.
        assert!(
            PIN_KEY_COMMANDS
                .iter()
                .all(|(_, command)| (*command as usize) < PIN_COMMAND_COUNT),
            "a command of `PIN_KEY_COMMANDS` is outside the counters reserved for them"
        );

        // The toggle is named where the hook reads it rather than numbered, because the flag that
        // tells its repeats from its presses is asked about by name.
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

    /// A key-down is a command for every one of the pin's own keys but the toggle, so a held arrow
    /// keeps walking the folder and only a held Space is swallowed.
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

    /// A Space released over a window that is not the pin's is a release the hook is never given, so
    /// a flag left standing across it is a film that cannot be held or let go of from the keyboard
    /// until the key is pressed and released where both halves can be seen.
    ///
    /// The caret's loss is the notice the flag is reconciled on, because it is the only one that is
    /// guaranteed to arrive: a Space let go of over the listing behind the pin — where a user types,
    /// where a file is renamed — is delivered to that window, and this hook is not told (see
    /// `pin_toggle_held_after`).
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

        // The flag is the toggle's own, so a message about any other key of the table leaves it
        // exactly as it found it — the caret's loss included, because an arrow cannot have told the
        // flag anything either way.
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

        // The play-row's flag is the toggle's twin: `Return` answers its repeats to nothing for
        // the same reason, and its release over another window is the same lost release.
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

    /// A key pressed plainly is the pin's to answer and a chord is not, which the hook reads from
    /// the pin's own rule rather than from the arm it happens to match on.
    ///
    /// The pin's own window swallows `Alt+F4` and `Alt+Tab` without answering them, so counting one
    /// here is a key acted on for a caret this app is in and let by for one it is not: a `Ctrl`+Left
    /// walked the pin's folder, and a `Ctrl`+Space held its film, each of them for a chord the pin
    /// itself had just thrown away (see `pin_key_message_acts`).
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

    /// **A Win chord is the Shell's and this pin's, and never the key table's.** `Win`+`Down` is the pin's
    /// own minimize, `Win`+`Shift`+`Left`/`Right` is the window carried to the display on that side, and
    /// every other arrow under `Win` is swallowed with nothing counted: a `Win`+`Up` passed on maximizes a
    /// window whose box the pin owns, and one passed to Explorer walks a listing the user is not in.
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

        // Counted by the loop are the three the pin acts on, and no other: a swallowed chord is a key no
        // counter is woken for, and a chord counted into a number nothing names is swallowed for nothing.
        assert_eq!(PinWinChord::Minimize.counted(), Some(0));
        assert_eq!(PinWinChord::MoveLeft.counted(), Some(1));
        assert_eq!(PinWinChord::MoveRight.counted(), Some(2));
        assert_eq!(PinWinChord::Swallowed.counted(), None);

        // And every counted chord is inside the counters the seam reserved for them, or it is a chord
        // swallowed for a number nothing drains.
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

        // **With no Win key held nothing changes at all**: the arrows walk the folder and the rest of the
        // table is what it was, Shift or no Shift.
        for vk in PIN_KEY_COMMANDS.iter().map(|(vk, _)| *vk) {
            for shift_down in [false, true] {
                assert_eq!(
                    pin_win_chord(vk, false, shift_down),
                    None,
                    "0x{vk:x} under no Win key is the key this hook has always answered"
                );
            }
        }

        // And the keys a Win chord must not take, because the Shell answers them itself: `Win`+`Space` is
        // the keyboard layout's and `Win`+`T` the taskbar's.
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

        // The window's own question takes the four arrows whichever way Shift is held, because it answers
        // them with a swallow rather than with a chord of its own.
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

    /// **A find bar that is up takes every key the pin answers by passing it on.** A key swallowed
    /// here never becomes the `WM_CHAR` a text field types from, so `Space` and `T` — a play/pause
    /// and a subtitle step to a film — used to be characters a query could not hold. The bar's own
    /// table reads them where they land instead (see `text_find::key_edit_with`).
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

        // Which is not the same as the pin's other two arms: a chord and a release are swallowed
        // by the pin and let through by the bar, and a Space still held counts nothing either way.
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

    /// The hook takes a key only while the caret is in one of *this* pin's two windows, so a pin up
    /// over a listing does not steal the arrows from it — and a pin that has just gone does not
    /// keep a stale handle's worth of them.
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

        // A pin showing a picture has no player, and the zero the loop publishes for it is a handle
        // to nothing rather than a handle to something.
        assert!(
            !pin_owns_caret(owner, 0, video),
            "with no player published there is no window of this pin's to take a key in"
        );

        // Whatever is behind the pin — the listing the pin is standing over, a name being typed into,
        // another program's window — is not one of the pin's, and the hook is not a global remap.
        assert!(
            !pin_owns_caret(owner, video, 0x3000),
            "a window that is not this pin's keeps its own keys, whatever the pin is showing"
        );
        assert!(
            !pin_owns_caret(owner, video, 0),
            "no window in front at all is not the pin's window"
        );

        // A pin that has just been closed leaves a stale handle published for one tick, and
        // comparing against it must not hand a stranger's keys to a window that is gone — nor let a
        // player that outlived its pin by a tick keep them.
        assert!(
            !pin_owns_caret(0, 0, owner),
            "with no pin published there is no pin that could own the caret"
        );
        assert!(
            !pin_owns_caret(0, video, video),
            "a player that outlived its pin by a tick does not own the caret either"
        );
    }

    /// A mouse pin button is counted where the mouse hook sees it rather than on a later tick:
    /// the edge rule is the keyboard hook's own, one press per physical press and a release that
    /// clears it.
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

    /// The preview shortcut is edge-triggered like the pin key and counted wherever it is
    /// pressed: a held key is one toggle, and the next press after a release is one again.
    #[test]
    fn the_preview_shortcut_toggles_once_per_press() {
        let binding = crate::shell::key_binding::parse_binding("f7").expect("a key");
        let packed = crate::shell::key_binding::packed_binding(&binding);
        let chords: [AtomicU64; crate::shell::key_binding::MAX_ALTERNATIVES] =
            std::array::from_fn(|index| AtomicU64::new(packed[index]));
        let down = AtomicU32::new(0);
        let presses = AtomicU32::new(0);
        let note = |is_down| {
            // The production gate is `|| true` (`note_toggle_edge`): counted wherever pressed.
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

    /// **The preview shortcut has one hand on the keyboard hook and another on the mouse
    /// hook, and the tick's resync lets go of a release neither was given.** A custom
    /// binding of `f7,mouse4`: the keyboard hook counts `f7` once per press and not its
    /// repeat, the mouse hook's own call counts the extra button through the same latch,
    /// and a bit left standing by a missed release is cleared by `resync_toggle_main_down`
    /// once the hook has been quiet about the key and the poll says it is up — so the next
    /// press counts as a press again.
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
        // A stamp of zero is the run having seen no edge: wait out the first millisecond so
        // the edge below can be stamped and the resync can tell how long ago it was.
        while this_runs_ms() == 0 {
            std::thread::sleep(std::time::Duration::from_millis(1));
        }

        // The keyboard hook's edge rule: F7 counts once per press, a repeat counts nothing,
        // and the release lets the latch go.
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

        // The mouse button never reaches the keyboard hook: the mouse hook's own call counts
        // it through the same latch, once per press.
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

        // A press whose release neither hook was given: the bit stands, and a resync the hook
        // has just had an edge for leaves it standing rather than disagreeing with a hand it
        // watched arrive.
        note_toggle_mouse_button(0x05, true);
        assert_eq!(TOGGLE_MAIN_DOWN.load(Ordering::Acquire), 0b10);
        resync_toggle_main_down();
        assert_eq!(
            TOGGLE_MAIN_DOWN.load(Ordering::Acquire),
            0b10,
            "an edge the hook has just seen stands whatever the poll says"
        );

        // Once the hook has been quiet about the key and the poll says it is up, the resync
        // lets the standing bit go: the next press is a first press again, not a repeat.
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

        // And the quiet the resync waits for is `A_LATCH_RESYNCS_AFTER_MS`: a hand still on
        // the key polls down and keeps its bit, while the same latch with the hook quiet
        // long enough is let go.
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

        // Pressing Alt alone latches the main-key bit, but companion Ctrl is NOT down.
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

        // Key-down in document does not clear latch; key-up / syskeyup does.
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

    /// **`Prioritize Shortcuts` takes the pin key back from a document's page, and only there.**
    /// The hook stands down for a document's window so the page is worked in; the one press it
    /// reclaims while a pin is up is the pin key bound to the keyboard, and only where the switch
    /// says the pin key is the pin's before the page's.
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
        // Space (0x20) is both default pin_key and PIN_COMMAND_TOGGLE_PLAYBACK.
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
