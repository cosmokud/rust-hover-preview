//! The facts the shell side and the preview-window side exchange, in one module.
//!
//! The tray, the explorer hook, the wheel watcher and the keyboard watcher are the main thread and the
//! threads Windows made for the two low-level hooks; the preview loop is a thread of its own drawing
//! layered windows. What crosses between them is small and deliberate, and it is of three kinds.
//! Values: a channel a `PreviewMessage` is sent on and an event a wait is woken by; the wheel notches a
//! hook counts and the loop drains; a pin's two window handles, the boxes a notch belongs to, whether a
//! pin is up, whether its find bar is, and whether the preview is the surface the pointer stands on.
//! Notices: the same, the other way — a setting the pin's own chrome asks the tray to turn, a shortcut
//! pressed at a preview, a line for the hook's trace — on a channel of its own.
//!
//! And the third kind, which is the reason this module is a doorway as much as a shelf: **every call one
//! side makes of the other is named from here**, even the ones that are calls today. A value can be
//! published where a caller cannot be, so the first two kinds are the whole of what a second process is
//! told; a call is not, and a call named from here is one whose body can become a message, a published
//! fact or a round trip without a call site to follow it. That is what the list of names at the end of
//! this module is for, and it is the one thing here that is not a fact either side owns: the folder walk
//! a pin steps through, the sort the listing is showing, the sizes a page can be drawn at.
//!
//! They used to live wherever the code that first needed one happened to be — the channel and its
//! event in `tick`, the wheel counts in `wheel_input`, the pin's published half in `key_input` — so
//! each side reached into the other side's module for a fact neither owned: `ui::preview_window` into
//! `shell` for a notch it did not count, `shell` into `ui` for the message it posts. That a module
//! line is not a thread line is exactly what read wrong there, and it is why a hook callback could be
//! found holding a type the drawing thread had defined.
//!
//! Nothing here is new. It is the same atomics, the same orderings and the same timing, and no reader
//! and no writer moves off the thread it was on: the hook still counts a notch, the loop still swaps
//! it, the loop still publishes a handle, the hook still reads it. **No fact here is read through a
//! lock**: the three `Mutex`es are the two channels' own — a sender and two ends — taken to send a
//! notice and to drain one on the thread that already owns the drain, and never inside a low-level
//! callback, which is the one place a lock is forbidden. Each accessor stays beside its static for the
//! reason the static is here at all: what is read and written together is one fact, and a count kept in
//! one file with its reader in another is a fact with two homes.
//!
//! The facts are one `#[repr(C)]` struct rather than a scatter of statics, and *where* that struct is
//! kept is settled once, at start-up: in a shared section this run opens, or in this process's own
//! copy. What is in here is the whole of what a second process is told, which is what makes the split
//! a change of one module.

pub(crate) use crate::ui::preview_window::PreviewCursorHover;
use crate::ui::preview_window::{AvoidRegion, PinPlanned, ScreenRegion};
use once_cell::sync::Lazy;
use std::cell::UnsafeCell;
use std::ffi::OsString;
use std::mem::size_of;
use std::ops::Deref;
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::path::{Path, PathBuf};
use std::sync::atomic::{
    AtomicBool, AtomicI32, AtomicIsize, AtomicPtr, AtomicU32, AtomicU64, AtomicUsize, Ordering,
};
use std::sync::mpsc::{Receiver, Sender};
use std::sync::Mutex;
use std::time::{SystemTime, UNIX_EPOCH};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{CloseHandle, HANDLE, HWND, INVALID_HANDLE_VALUE};
use windows::Win32::System::Memory::{
    CreateFileMappingW, MapViewOfFile, OpenFileMappingW, FILE_MAP_ALL_ACCESS, PAGE_READWRITE,
};
use windows::Win32::System::SystemInformation::GetTickCount64;
use windows::Win32::System::Threading::{
    CreateEventW, GetCurrentProcessId, OpenEventW, ResetEvent, SetEvent, WaitForMultipleObjects,
    WaitForSingleObject, EVENT_MODIFY_STATE,
};
use windows::Win32::UI::WindowsAndMessaging::{
    GetWindowThreadProcessId, MsgWaitForMultipleObjectsEx, PeekMessageW, MSG, MWMO_INPUTAVAILABLE,
    PM_NOREMOVE, QS_ALLINPUT,
};

/// What one viewer of this run knows about its own window: the block it stands in.
///
/// **A run's facts are not one record but a run's and a window's.** Two viewers stand at once once a
/// pin has been detached — the one serving the hovers and the one standing as a window of its own — and
/// everything either published used to land in the same field: a notch turned over the detached pin was
/// claimed by the hover's viewer, and the window under the pointer, the boxes a notch belongs to, the
/// engine's window and the pin's own handles were whichever viewer wrote last. So what one viewer
/// publishes about its own window is a block of its own (see `SeamFacts`), and a process reaches its
/// own block with `the_facts` and another's with `facts_of`, by pid.
///
/// **One type, one home per block.** A reader below names a field through a `Fact` rather than naming a
/// static, so nothing outside this module knows which block it is inside, and the code that counts a
/// notch inside a low-level hook is the same code whichever block it lands in.
///
/// The layout has to be the same bytes in both processes, which is why this is `#[repr(C)]` with an
/// atomic and nothing else in every field: no padding the compiler invented between one process's copy
/// and the other's, and nothing in it that is not a number. `AtomicU64` and `AtomicIsize` are
/// word-sized and word-aligned and `AtomicBool` is one byte, so two processes agree about where a field
/// starts.
///
/// What each field is and why it exists is said beside its `Fact` in the rest of this module.
/// Transitional `owner` sentinel held while a slot is being reset before publishing the new PID.
const CLAIMING_OWNER: u32 = u32::MAX;

#[repr(C)]
pub(crate) struct ViewerFacts {
    /// The pid of the process standing in this block, or 0 while it is free: claimed once, at start-up,
    /// by the viewer that draws in it (see `claim_a_block`).
    owner: AtomicU32,
    text_scroll_delta: AtomicI32,
    pin_zoom_delta: AtomicI32,
    pin_volume_delta: AtomicI32,
    pin_fps_delta: AtomicI32,
    pin_text_size_delta: AtomicI32,
    pin_playlist_delta: AtomicI32,
    preview_under_pointer: AtomicU32,
    pin_keys_owner: AtomicU64,
    pin_keys_video: AtomicU64,
    pin_keys_topmost: AtomicBool,
    pin_follows_the_listing: AtomicBool,
    /// Whether the supported listing in front has an item of its file view focused (see
    /// `PIN_LISTING_ITEM_FOCUSED`).
    pin_listing_item_focused: AtomicBool,
    /// Pin-key commands seen since this was last called, one per press, in the order pressed.
    ///
    /// Drained by the preview loop on the same tick that drains the pin key's own counter, so a
    /// command travels the same path a press of the pin's own caption button does: it is queued, and
    /// the loop acts on it (see `ask_pin`). One count per command of `PIN_KEY_COMMANDS`, in the order
    /// that table lists them.
    pin_key_presses: [AtomicU32; PIN_COMMAND_COUNT],
    /// Win chords the hook took for this block's pin, one count per chord, in the order
    /// `PIN_WIN_CHORDS` lists them (see `take_pin_win_chords`).
    ///
    /// Apart from the table above because a Win chord is not a key of the pin's: it is the Shell's own
    /// arrangement of a window, answered by this app only because the box is the pin's (see
    /// `key_input::pin_win_chord`).
    pin_win_chords: [AtomicU32; PIN_WIN_CHORD_COUNT],
    pin_find_bar_up: AtomicBool,
    /// Whether the caret is in the playlist band's search field (see `PIN_PLAYLIST_SEARCH_UP`).
    pin_playlist_search_up: AtomicBool,
    pin_up: AtomicBool,
    pin_end_requested: AtomicBool,
    pin_menu_dismiss_requested: AtomicBool,
    pin_menu_pressed: AtomicBool,
    pin_resumed: AtomicBool,
    pin_handed_off: AtomicBool,
    pin_bubble_hwnd: AtomicIsize,
    pin_menu_hwnd: AtomicIsize,
    pin_file_in_flight: AtomicU64,
    /// The window a pin is to be put behind, or zero where nothing is asked (see
    /// `ask_the_pin_to_go_behind`).
    pin_behind_ask: AtomicIsize,
    /// The path of the file a pin is showing, one UTF-16 unit to a word, and how many of them are the path
    /// (see `publish_the_pinned_path`).
    pin_path: [AtomicU32; SEAM_PIN_PATH_UNITS],
    pin_path_len: AtomicU32,
    /// A count of the writes to `pin_path`, odd in the middle of one, so that a reader can tell a name it
    /// read whole from one it read being written.
    pin_path_writing: AtomicU32,
    /// The file under the pointer, published by the hook so that a pin key pressed with nothing on screen
    /// to pin has a file to name, in the same shape as `pin_path` (see `publish_the_pointer_file`).
    pointer_path: [AtomicU32; SEAM_POINTER_PATH_UNITS],
    pointer_path_len: AtomicU32,
    pointer_path_writing: AtomicU32,
    /// The five boxes, each packed the way `PublishedRegion` packs one (see there).
    pin_volume_region: AtomicU64,
    pin_fps_region: AtomicU64,
    text_scroll_region: AtomicU64,
    text_size_region: AtomicU64,
    pin_zoom_region: AtomicU64,
    models_band: AtomicU64,
    pin_playlist_band: AtomicU64,
    /// The box the pinned window stands in (see `PIN_WINDOW_BOX`).
    pin_window_box: AtomicU64,
    models_notches: AtomicI32,
    models_notch_point: AtomicU64,
    pin_presses: AtomicU32,
    /// Which of this app's own surfaces the pointer stands on, one bit a surface (see
    /// `cursor_preview_hover`): the preview's picture, the player's window, the engine's, or none.
    preview_hover: AtomicU32,
    /// The box the preview surface on screen stands in (see `preview_screen_rect`).
    preview_rect: AtomicU64,
    /// Whether the page the engine is drawing is one that runs, and whether a drag that began on it is
    /// still down — the two halves of the page rule that are the viewer's to know (see
    /// `ENGINE_PAGE_RUNS`).
    engine_page_runs: AtomicBool,
    engine_page_drag: AtomicBool,
    /// The window the engine draws in while it has one, and whether it is showing a document: the two
    /// answers the tray's own key and press hooks ask about a preview whose window is the viewer's (see
    /// `ENGINE_HWND` and `ENGINE_SHOWING`).
    engine_hwnd: AtomicIsize,
    engine_showing: AtomicBool,
    /// Whether a text preview in full mode is on screen, and whether a spinner is standing in for a
    /// page that is on its way. Both hold the pointer; what they hold it *through* differs (see
    /// `TEXT_PREVIEW_HOLDING` and the two boxes below).
    text_preview_holding: AtomicBool,
    waiting_preview_holding: AtomicBool,
    /// The two boxes a text preview or a pin holds the pointer through, packed the way
    /// `PublishedRegion` packs one (see `HOLD_REGION_JOURNEY`).
    hold_region_journey: AtomicU64,
    hold_region_preview: AtomicU64,
    /// The box the view drew the item under the pointer in (see `POINTER_ITEM_BOX`).
    pointer_item_box: AtomicU64,
    /// The left button's state and how many presses it has taken, published by the one place in this
    /// app that reads the buttons (see `PIN_MEDIA_LEFT_DOWN`).
    pin_media_left_down: AtomicBool,
    pin_media_left_presses: AtomicU64,
    /// The monotonic tick count of the preview loop's last tick, in milliseconds since the machine
    /// started: a clock both processes can read and no wall-clock adjustment moves (see
    /// `preview_stall_ms`).
    preview_alive_tick_ms: AtomicU64,
    /// Whether a cold pin press is owed a promotion through the synthetic hover it raised (see
    /// `event_loop`'s `cold_promote_owed`). Published so the hook drops its held-back one-shot hide
    /// before it runs rather than tearing the hover down before it can promote.
    cold_pin_promotion_owed: AtomicBool,
    /// The boxes a standing pin's own buttons answer a press in, each packed whole, and `NO_REGION`
    /// for the ones this pin has no button in (see `pin_button_covers`).
    pin_buttons: [AtomicU64; PIN_BUTTONS],
}

// Safety: every field is an atomic, and nothing here is a reference into this process, which is what
// makes the same type usable as a section two processes map.
unsafe impl Sync for ViewerFacts {}

impl ViewerFacts {
    /// Every fact of a window at rest: no box published, no pin up, nothing counted.
    const fn new() -> Self {
        Self {
            owner: AtomicU32::new(0),
            text_scroll_delta: AtomicI32::new(0),
            pin_zoom_delta: AtomicI32::new(0),
            pin_volume_delta: AtomicI32::new(0),
            pin_fps_delta: AtomicI32::new(0),
            pin_text_size_delta: AtomicI32::new(0),
            pin_playlist_delta: AtomicI32::new(0),
            preview_under_pointer: AtomicU32::new(0),
            pin_keys_owner: AtomicU64::new(0),
            pin_keys_video: AtomicU64::new(0),
            pin_keys_topmost: AtomicBool::new(false),
            pin_follows_the_listing: AtomicBool::new(false),
            pin_listing_item_focused: AtomicBool::new(false),
            pin_key_presses: [const { AtomicU32::new(0) }; PIN_COMMAND_COUNT],
            pin_win_chords: [const { AtomicU32::new(0) }; PIN_WIN_CHORD_COUNT],
            pin_find_bar_up: AtomicBool::new(false),
            pin_playlist_search_up: AtomicBool::new(false),
            pin_up: AtomicBool::new(false),
            pin_end_requested: AtomicBool::new(false),
            pin_menu_dismiss_requested: AtomicBool::new(false),
            pin_menu_pressed: AtomicBool::new(false),
            pin_resumed: AtomicBool::new(false),
            pin_handed_off: AtomicBool::new(false),
            pin_bubble_hwnd: AtomicIsize::new(0),
            pin_menu_hwnd: AtomicIsize::new(0),
            pin_file_in_flight: AtomicU64::new(0),
            pin_behind_ask: AtomicIsize::new(0),
            pin_path: [const { AtomicU32::new(0) }; SEAM_PIN_PATH_UNITS],
            pin_path_len: AtomicU32::new(0),
            pin_path_writing: AtomicU32::new(0),
            pointer_path: [const { AtomicU32::new(0) }; SEAM_POINTER_PATH_UNITS],
            pointer_path_len: AtomicU32::new(0),
            pointer_path_writing: AtomicU32::new(0),
            pin_volume_region: AtomicU64::new(NO_REGION),
            pin_fps_region: AtomicU64::new(NO_REGION),
            text_scroll_region: AtomicU64::new(NO_REGION),
            text_size_region: AtomicU64::new(NO_REGION),
            pin_zoom_region: AtomicU64::new(NO_REGION),
            models_band: AtomicU64::new(NO_REGION),
            pin_playlist_band: AtomicU64::new(NO_REGION),
            pin_window_box: AtomicU64::new(NO_REGION),
            models_notches: AtomicI32::new(0),
            models_notch_point: AtomicU64::new(0),
            pin_presses: AtomicU32::new(0),
            preview_hover: AtomicU32::new(0),
            preview_rect: AtomicU64::new(NO_REGION),
            engine_page_runs: AtomicBool::new(false),
            engine_page_drag: AtomicBool::new(false),
            engine_hwnd: AtomicIsize::new(0),
            engine_showing: AtomicBool::new(false),
            text_preview_holding: AtomicBool::new(false),
            waiting_preview_holding: AtomicBool::new(false),
            hold_region_journey: AtomicU64::new(NO_REGION),
            hold_region_preview: AtomicU64::new(NO_REGION),
            pointer_item_box: AtomicU64::new(NO_REGION),
            pin_media_left_down: AtomicBool::new(false),
            pin_media_left_presses: AtomicU64::new(0),
            preview_alive_tick_ms: AtomicU64::new(0),
            cold_pin_promotion_owed: AtomicBool::new(false),
            pin_buttons: [const { AtomicU64::new(NO_REGION) }; PIN_BUTTONS],
        }
    }

    /// Zero/reset all mutable fields back to at-rest defaults before exposing a reclaimed slot's PID.
    fn reset(&self) {
        self.text_scroll_delta.store(0, Ordering::Relaxed);
        self.pin_zoom_delta.store(0, Ordering::Relaxed);
        self.pin_volume_delta.store(0, Ordering::Relaxed);
        self.pin_fps_delta.store(0, Ordering::Relaxed);
        self.pin_text_size_delta.store(0, Ordering::Relaxed);
        self.pin_playlist_delta.store(0, Ordering::Relaxed);
        self.preview_under_pointer.store(0, Ordering::Relaxed);
        self.pin_keys_owner.store(0, Ordering::Relaxed);
        self.pin_keys_video.store(0, Ordering::Relaxed);
        self.pin_keys_topmost.store(false, Ordering::Relaxed);
        self.pin_follows_the_listing.store(false, Ordering::Relaxed);
        self.pin_listing_item_focused
            .store(false, Ordering::Relaxed);
        for slot in &self.pin_key_presses {
            slot.store(0, Ordering::Relaxed);
        }
        for slot in &self.pin_win_chords {
            slot.store(0, Ordering::Relaxed);
        }
        self.pin_find_bar_up.store(false, Ordering::Relaxed);
        self.pin_playlist_search_up.store(false, Ordering::Relaxed);
        self.pin_up.store(false, Ordering::Relaxed);
        self.pin_end_requested.store(false, Ordering::Relaxed);
        self.pin_menu_dismiss_requested
            .store(false, Ordering::Relaxed);
        self.pin_menu_pressed.store(false, Ordering::Relaxed);
        self.pin_resumed.store(false, Ordering::Relaxed);
        self.pin_handed_off.store(false, Ordering::Relaxed);
        self.pin_bubble_hwnd.store(0, Ordering::Relaxed);
        self.pin_menu_hwnd.store(0, Ordering::Relaxed);
        self.pin_file_in_flight.store(0, Ordering::Relaxed);
        self.pin_behind_ask.store(0, Ordering::Relaxed);
        for unit in &self.pin_path {
            unit.store(0, Ordering::Relaxed);
        }
        self.pin_path_len.store(0, Ordering::Relaxed);
        self.pin_path_writing.store(0, Ordering::Relaxed);
        for unit in &self.pointer_path {
            unit.store(0, Ordering::Relaxed);
        }
        self.pointer_path_len.store(0, Ordering::Relaxed);
        self.pointer_path_writing.store(0, Ordering::Relaxed);
        self.pin_volume_region.store(NO_REGION, Ordering::Relaxed);
        self.pin_fps_region.store(NO_REGION, Ordering::Relaxed);
        self.text_scroll_region.store(NO_REGION, Ordering::Relaxed);
        self.text_size_region.store(NO_REGION, Ordering::Relaxed);
        self.pin_zoom_region.store(NO_REGION, Ordering::Relaxed);
        self.models_band.store(NO_REGION, Ordering::Relaxed);
        self.pin_playlist_band.store(NO_REGION, Ordering::Relaxed);
        self.pin_window_box.store(NO_REGION, Ordering::Relaxed);
        self.models_notches.store(0, Ordering::Relaxed);
        self.models_notch_point.store(0, Ordering::Relaxed);
        self.pin_presses.store(0, Ordering::Relaxed);
        self.preview_hover.store(0, Ordering::Relaxed);
        self.preview_rect.store(NO_REGION, Ordering::Relaxed);
        self.engine_page_runs.store(false, Ordering::Relaxed);
        self.engine_page_drag.store(false, Ordering::Relaxed);
        self.engine_hwnd.store(0, Ordering::Relaxed);
        self.engine_showing.store(false, Ordering::Relaxed);
        self.text_preview_holding.store(false, Ordering::Relaxed);
        self.waiting_preview_holding.store(false, Ordering::Relaxed);
        self.hold_region_journey.store(NO_REGION, Ordering::Relaxed);
        self.hold_region_preview.store(NO_REGION, Ordering::Relaxed);
        self.pointer_item_box.store(NO_REGION, Ordering::Relaxed);
        self.pin_media_left_down.store(false, Ordering::Relaxed);
        self.pin_media_left_presses.store(0, Ordering::Relaxed);
        self.preview_alive_tick_ms.store(0, Ordering::Relaxed);
        self.cold_pin_promotion_owed.store(false, Ordering::Relaxed);
        for btn in &self.pin_buttons {
            btn.store(NO_REGION, Ordering::Relaxed);
        }
        sync_wheel_region_bit_for(self);
    }

    /// Whether any of the wheel regions this block publishes holds a box.
    fn a_wheel_region_is_published(&self) -> bool {
        [
            &self.pin_volume_region,
            &self.pin_fps_region,
            &self.text_scroll_region,
            &self.text_size_region,
            &self.pin_zoom_region,
            &self.models_band,
            &self.pin_playlist_band,
        ]
        .iter()
        .any(|cell| cell.load(Ordering::Acquire) != NO_REGION)
    }
}

/// How many viewers one run may have standing at once, which is how many blocks its section holds:
/// the tray's own, the viewer serving the hovers, and one per pin detached into a window of its own.
///
/// **Sized against the windows a run may leave standing beside the hovers**: `DETACHED_VIEWERS` of them,
/// each a viewer that keeps the block it claimed for as long as its window stands, plus the tray's block,
/// plus the serving viewer's, plus two replacements that may be beginning before the notice retiring the
/// viewer before them is read. A block whose viewer has gone is claimed again by the next one (see
/// `claim_a_block`), so what this has to hold is the windows a run is standing, not every viewer it ever
/// began.
const SEAM_VIEWERS: usize = DETACHED_VIEWERS + 4;

/// The facts of a run: the blocks its viewers stand in, and the two things that are the run's own.
///
/// **Where a window's facts end and the run's begin** is the whole of what this split is. A block holds
/// what one viewer published about the window it draws and the counts turned at it; what is here holds
/// the two rings the messages cross on, and the two counts a hook of the tray's keeps for the run rather
/// than for a window — the pin key's held chords, which are one hand, and the preview shortcut's
/// presses, which turn one setting.
///
/// **The run keeps one block of its own and no window in it.** A block is a place, and the tray stands in
/// the first of them for the reason every process of a run does: `the_facts` answers with it, and a
/// process with no block of its own would be answered with a viewer's. What it publishes is never
/// written there — the tray draws no window, so every fact it owns goes into the block the hovers are
/// served from (see `the_serving_facts`) or into every block standing (see `note_a_pin_press`).
///
/// The section a run opens is one of these, which is what makes a viewer's block the same address in
/// both processes (see `a_section_of_this_run`).
#[repr(C)]
pub(crate) struct SeamFacts {
    viewers: [ViewerFacts; SEAM_VIEWERS],
    /// Messages the tray side sends the preview side, and the other way, each with an event of its own
    /// to wake the reader (see `SeamRing`).
    preview_ring: SeamRing,
    tray_ring: SeamRing,
    /// The pin key's main keys that are held, as a bit per chord slot.
    ///
    /// The run's rather than a window's because a hand is one hand: the hook that counts an edge reads
    /// it twice a message to tell a press from a repeat, and every viewer's band-hold reads the same
    /// answer (see `PIN_MAIN_DOWN`).
    pin_main_down: AtomicU32,
    /// Preview-shortcut presses seen over Explorer since the last drain: the setting they turn is the
    /// run's, so a press is one flip whichever preview loop reads it first (see `TOGGLE_PRESSES`).
    toggle_presses: AtomicU32,
    /// Wheel notches the run's one wheel hook has seen (see `WHEEL_TICKS`).
    wheel_ticks: AtomicU64,
    /// Whether the Explorer hook loop is in its idle backoff wait (see
    /// `HOOK_IDLE_BACKED_OFF`): the mouse and keyboard hooks clear it and wake the loop
    /// when an edge arrives while it is set.
    hook_idle_backed_off: AtomicBool,
    /// One bit per block that has a wheel region published (see
    /// `a_wheel_region_is_published`): a block is cleared on every publish that empties
    /// its wheel regions and when the block is reset on release or reclaim.
    wheel_region_blocks: AtomicU32,
    /// The ticket the next keyboard or mouse action is numbered with (see
    /// `note_a_keyboard_navigation_action` and `note_a_mouse_action`).
    input_action_ticket: AtomicU64,
    /// The ticket of the last keyboard navigation action over a listing (see
    /// `note_a_keyboard_navigation_action`).
    last_keyboard_action: AtomicU64,
    /// The ticket of the last mouse action (see `note_a_mouse_action`).
    last_mouse_action: AtomicU64,
    /// The ticket of the last selection or focus change a listing reported after applying input
    /// (see `note_a_listing_selection_event`).
    selection_event_ticket: AtomicU64,
    /// The monotonic number of the last pin-key press a hook counted (see `PIN_PRESS_SEQ`).
    pin_press_seq: AtomicU64,
    /// The press-time snapshot of the last counted pin-key press (see `note_a_pin_press_at`):
    /// whether the keyboard moved last, whether a supported listing was in front, the point the
    /// press was made at, the wheel count when it was counted, and whether any snapshot has been
    /// written yet.
    pin_press_keyboard_last: AtomicBool,
    pin_press_explorer_fg: AtomicBool,
    pin_press_point: AtomicU64,
    pin_press_wheel_tick: AtomicU64,
    pin_press_has_snapshot: AtomicBool,
    /// The ticket of the last pick click the mouse hook counted, the point it landed at, and
    /// whether it landed outside this app's own windows (see `note_a_click`).
    click_ticket: AtomicU64,
    click_point: AtomicU64,
    click_outside_ours: AtomicBool,
    /// The last `PIN_PRESS_SEQ` the Explorer hook answered with the file under the pointer (see
    /// `PIN_PRESS_ANSWERED_SEQ`).
    pin_press_answered_seq: AtomicU64,
    /// Whether a browse dialog is a listing the app previews a file in (see
    /// `BROWSE_DIALOG_PREVIEWS`): the run's rather than a block's, a setting being one setting for
    /// every window of the run.
    browse_dialog_previews: AtomicBool,
    /// Whether voidtools Everything's result window is a listing the app previews a file in (see
    /// `EVERYTHING_PREVIEWS`), for the same reason.
    everything_previews: AtomicBool,
    /// Whether a Q-Dir pane is a listing the app previews a file in (see `Q_DIR_PREVIEWS`), for the same
    /// reason.
    q_dir_previews: AtomicBool,
    /// Whether a rustyfiles window is a listing the app previews a file in (see
    /// `RUSTYFILES_PREVIEWS`), for the same reason.
    rustyfiles_previews: AtomicBool,
    /// Whether an Arke window is a listing the app previews a file in (see `ARKE_PREVIEWS`), for the
    /// same reason.
    arke_previews: AtomicBool,
    /// Whether any other GPUI window is a listing the app previews a file in (see
    /// `GPUI_APP_PREVIEWS`), for the same reason.
    gpui_app_previews: AtomicBool,
    /// When the run last saw a hover, preview or pin event, in milliseconds on the machine's
    /// monotonic tick count: the clock `Engine → Away Timer` counts from (see `app::afk`).
    ///
    /// **It is the run's own rather than a window's because the two things it bounds live in
    /// different processes.** The event that stamps it may be seen in either process, and what
    /// the clock decides — an engine let go, a cache flushed — is read in either. An `Instant` is
    /// a process's own and means nothing across that boundary, and the wall clock can be stepped
    /// by NTP or by hand, so what crosses is `GetTickCount64`'s milliseconds since the machine
    /// started; `0` means no activity has been recorded yet.
    last_activity_tick_ms: AtomicU64,
    /// Whether a document's own viewer window is on the screen in any viewer of the run (see
    /// `A_DOCUMENT_VIEWER_IS_UP`).
    document_viewer_up: AtomicBool,
    /// Whether any viewer of the run may have a player process standing (see
    /// `A_PLAYER_MAY_BE_RUNNING`).
    player_may_be_running: AtomicBool,
    /// Monotonic config revision counter bumped on live config publication.
    config_generation: AtomicU64,
    /// Set by tray on graceful exit so serving and detached viewers tear down cleanly before job close.
    shutdown_requested: AtomicBool,
}

// Safety: every field is an atomic or a block of them, and the two rings are written through their own
// claims (see `SeamRing::push`). Nothing here is a reference into this process, which is what makes the
// same type usable as a section.
unsafe impl Sync for SeamFacts {}

impl SeamFacts {
    /// Every fact of the run at rest: no block stood in, no pin up, nothing counted.
    const fn new() -> Self {
        Self {
            viewers: [const { ViewerFacts::new() }; SEAM_VIEWERS],
            preview_ring: SeamRing::new(),
            tray_ring: SeamRing::new(),
            pin_main_down: AtomicU32::new(0),
            toggle_presses: AtomicU32::new(0),
            wheel_ticks: AtomicU64::new(0),
            hook_idle_backed_off: AtomicBool::new(false),
            wheel_region_blocks: AtomicU32::new(0),
            input_action_ticket: AtomicU64::new(0),
            last_keyboard_action: AtomicU64::new(0),
            last_mouse_action: AtomicU64::new(0),
            selection_event_ticket: AtomicU64::new(0),
            pin_press_seq: AtomicU64::new(0),
            pin_press_keyboard_last: AtomicBool::new(false),
            pin_press_explorer_fg: AtomicBool::new(false),
            pin_press_point: AtomicU64::new(0),
            pin_press_wheel_tick: AtomicU64::new(0),
            pin_press_has_snapshot: AtomicBool::new(false),
            click_ticket: AtomicU64::new(0),
            click_point: AtomicU64::new(0),
            click_outside_ours: AtomicBool::new(false),
            pin_press_answered_seq: AtomicU64::new(0),
            browse_dialog_previews: AtomicBool::new(true),
            everything_previews: AtomicBool::new(true),
            q_dir_previews: AtomicBool::new(true),
            rustyfiles_previews: AtomicBool::new(true),
            arke_previews: AtomicBool::new(true),
            gpui_app_previews: AtomicBool::new(false),
            last_activity_tick_ms: AtomicU64::new(0),
            document_viewer_up: AtomicBool::new(false),
            player_may_be_running: AtomicBool::new(false),
            config_generation: AtomicU64::new(0),
            shutdown_requested: AtomicBool::new(false),
        }
    }

    /// The block the viewer `pid` stands in, or `None` where no viewer of that pid is standing.
    fn facts_of_at(&'static self, pid: u32) -> Option<(usize, &'static ViewerFacts)> {
        if pid == 0 || pid == CLAIMING_OWNER {
            return None;
        }

        self.viewers
            .iter()
            .enumerate()
            .find(|(_, block)| block.owner.load(Ordering::Acquire) == pid)
    }

    /// The block the viewer `pid` stands in, or `None` where no viewer of that pid is standing.
    #[cfg(test)]
    fn facts_of(&'static self, pid: u32) -> Option<&'static ViewerFacts> {
        self.facts_of_at(pid).map(|(_, block)| block)
    }

    /// The blocks a question about the run's pin is asked of, and the ones a number the run keeps for its
    /// windows is written into: every block a viewer stands in, or the one block a process publishes into
    /// where it is a viewer itself, or where nothing is claimed at all and it is a run drawing its own
    /// previews (see `asked_blocks`).
    fn blocks(
        &'static self,
        own: &'static ViewerFacts,
        a_viewer: bool,
    ) -> [Option<&'static ViewerFacts>; SEAM_VIEWERS] {
        let mut blocks = [None; SEAM_VIEWERS];

        if a_viewer {
            blocks[0] = Some(own);
            return blocks;
        }

        let mut any_claimed = false;
        for (at, (slot, block)) in blocks.iter_mut().zip(self.viewers.iter()).enumerate() {
            let owner = block.owner.load(Ordering::Acquire);
            if owner == 0 || owner == CLAIMING_OWNER {
                continue;
            }
            any_claimed = true;
            // **A block whose owner has gone is a viewer that crashed.** Its last published facts stay
            // in the section — `pin_up` included — because no code in that process ran to withdraw
            // them. Reading them would keep the pin gate up for the rest of the run (no hovers, no
            // replacement pin window) and let a dead window's last box answer presses; the next viewer
            // claims a block and starts at rest (see `claim_a_block`).
            if owner_is_alive(at, owner) {
                *slot = Some(block);
            }
        }

        // Nothing is claimed at all: this is a run of one process drawing its own previews, and the
        // block it publishes into is the one every question about the run is asked of (see `the_facts`).
        if !any_claimed {
            blocks[0] = Some(own);
        }

        blocks
    }

    /// Claim a free or dead-owner block of this run for `pid`, resetting all mutable fields before
    /// publishing `pid` so concurrent readers never observe stale dead-viewer state.
    fn claim_a_block(&self, pid: u32) -> Option<usize> {
        self.claim_a_block_with(pid, crate::app::engine_processes::is_running)
    }

    fn claim_a_block_with(&self, pid: u32, is_alive: impl Fn(u32) -> bool) -> Option<usize> {
        if pid == 0 || pid == CLAIMING_OWNER {
            return None;
        }

        for (at, block) in self.viewers.iter().enumerate() {
            if block
                .owner
                .compare_exchange(0, CLAIMING_OWNER, Ordering::AcqRel, Ordering::Acquire)
                .is_ok()
            {
                block.reset();
                block.owner.store(pid, Ordering::Release);
                return Some(at);
            }
        }

        for (at, block) in self.viewers.iter().enumerate() {
            let gone = block.owner.load(Ordering::Acquire);
            if gone == 0 || gone == CLAIMING_OWNER || gone == pid || is_alive(gone) {
                continue;
            }

            if block
                .owner
                .compare_exchange(gone, CLAIMING_OWNER, Ordering::AcqRel, Ordering::Acquire)
                .is_ok()
            {
                block.reset();
                block.owner.store(pid, Ordering::Release);
                return Some(at);
            }
        }

        None
    }

    /// Whether a viewer begun now could stand in the run's facts: a block free, or one whose viewer has
    /// gone (see `claim_a_block`).
    ///
    /// Asked before a pin is detached into a window of its own, which is the one road on this side that
    /// needs a block the run does not already have: the window keeps the block it stands in, and the tray
    /// begins a viewer for the hovers that one leaves (see `pin_detach::detach_the_pinned_window`).
    fn a_block_can_be_had(&self) -> bool {
        self.viewers.iter().any(|block| {
            let owner = block.owner.load(Ordering::Acquire);
            owner == 0
                || (owner != CLAIMING_OWNER && !crate::app::engine_processes::is_running(owner))
        })
    }

    /// Whether any claimed block belongs to a live process other than `exclude_pids`.
    fn has_live_viewer_excluding(
        &self,
        exclude_pids: &[u32],
        is_alive: impl Fn(u32) -> bool,
    ) -> bool {
        self.viewers.iter().any(|block| {
            let owner = block.owner.load(Ordering::Acquire);
            owner != 0
                && owner != CLAIMING_OWNER
                && !exclude_pids.contains(&owner)
                && is_alive(owner)
        })
    }
}

/// How many UTF-16 units of a pin's path the facts carry, which is how long a name a pin can be showing
/// there (see `publish_the_pinned_path`).
const SEAM_PIN_PATH_UNITS: usize = SEAM_TEXT_UNITS;

/// How many UTF-16 units of the file under the pointer the facts carry, which is how long a name a cold
/// pin can be asked for (see `publish_the_pointer_file`): the same bound a pin's own name is carried under.
const SEAM_POINTER_PATH_UNITS: usize = SEAM_TEXT_UNITS;

/// How many messages one direction's ring holds, which is how far a sender may be behind before a
/// message is dropped rather than kept.
const SEAM_RING_SLOTS: usize = 64;

/// How many UTF-16 units of text a slot carries, which is how long a path it can name (see
/// `SeamMessage`, and `send_preview` for the road a longer one takes: it stays in the process that made
/// it, where that process reads a channel of its own, and is a message the viewer never hears where it
/// does not — the tray, which is why the bound is named on the trace rather than left to be guessed).
const SEAM_TEXT_UNITS: usize = 512;

/// How many numbers a slot carries, which is as many as the widest variant writes.
const SEAM_NUMBERS: usize = 10;

/// How many boxes a standing pin's own buttons can answer a press in: the nine controls a sound's card
/// carries, and the room a caption's buttons take as one (see `pin_button_covers`).
pub(crate) const PIN_BUTTONS: usize = 10;

/// One direction's ring of fixed slots: messages claimed in one order and read in that same order.
///
/// It is a ring rather than a queue because it lives in a section two processes share, where nothing may
/// be allocated and no pointer may be handed across: the slots are the storage, and the two counters say
/// how far each end has got. **A full ring is a message lost, never a wait.** A sender is a low-level
/// hook callback as often as it is a tick, and a hook held until the other side read would stop every
/// wheel message on the desktop with it; so a claim that finds no room drops the message and traces the
/// loss (see `note_a_lost_message`). A ring this size over a pointer-paced hover is a loss that does not
/// happen.
///
/// The senders of a direction are not always one thread — a hover is sent from a hook as well as from
/// the pointer's own drag — so a slot is claimed with a compare and swap, and the payload is written
/// after the claim and before the slot is said to be filled. The reader is one thread per direction: the
/// preview loop for one, the hook loop for the other.
#[repr(C)]
struct SeamRing {
    /// Slots claimed so far, monotonic: the slot a claim takes is `claimed % SEAM_RING_SLOTS`.
    claimed: AtomicU32,
    /// Slots read so far, monotonic. `claimed - read` is how full the ring is.
    read: AtomicU32,
    /// Per slot, one more than the claim that wrote it, or zero while it holds nothing: a reader that
    /// finds the number it is waiting for knows the payload under it is whole.
    filled: [AtomicU32; SEAM_RING_SLOTS],
    /// The messages themselves, written through a claim rather than through a `&self`.
    slots: [UnsafeCell<SeamMessage>; SEAM_RING_SLOTS],
}

impl SeamRing {
    const fn new() -> Self {
        Self {
            claimed: AtomicU32::new(0),
            read: AtomicU32::new(0),
            filled: [const { AtomicU32::new(0) }; SEAM_RING_SLOTS],
            slots: [const { UnsafeCell::new(SeamMessage::EMPTY) }; SEAM_RING_SLOTS],
        }
    }

    /// Put `message` in the next free slot, or answer `false` where the ring was full (see the type).
    fn push(&self, message: SeamMessage, direction: &str) -> bool {
        let mut claimed = self.claimed.load(Ordering::Relaxed);
        loop {
            let read = self.read.load(Ordering::Acquire);
            if claimed.wrapping_sub(read) as usize >= SEAM_RING_SLOTS {
                note_a_lost_message(direction);
                return false;
            }

            match self.claimed.compare_exchange_weak(
                claimed,
                claimed.wrapping_add(1),
                Ordering::AcqRel,
                Ordering::Relaxed,
            ) {
                Ok(_) => break,
                Err(actual) => claimed = actual,
            }
        }

        let slot = claimed as usize % SEAM_RING_SLOTS;
        // Safety: the claim above is this sender's own, so no other sender writes this slot until the
        // ring has been read a whole turn past it, and the reader reads it only once `filled` names it.
        unsafe {
            self.slots[slot].get().write(message);
        }
        // The write is what makes the slot whole: nothing reads it before this names it.
        // shortcut: after 2^32 messages the claim that fills a slot wraps onto the value a reader reads as
        // empty; upgrade if one direction of a session ever carries that many.
        self.filled[slot].store(claimed.wrapping_add(1), Ordering::Release);
        true
    }

    /// Take the next message, or `None` where there is nothing to read yet.
    fn pop(&self) -> Option<SeamMessage> {
        let read = self.read.load(Ordering::Relaxed);
        let slot = read as usize % SEAM_RING_SLOTS;
        if self.filled[slot].load(Ordering::Acquire) != read.wrapping_add(1) {
            return None;
        }

        // Safety: `filled` names this claim, so the payload under it is whole, and no sender touches the
        // slot again until the ring has been read a whole turn past it.
        let message = unsafe { self.slots[slot].get().read() };
        self.read.store(read.wrapping_add(1), Ordering::Release);
        Some(message)
    }
}

/// The facts of a run that has no section: this process's own copy, which is where every test and every
/// start-up that could not open one publishes.
static LOCAL_FACTS: SeamFacts = SeamFacts::new();

/// Where a run's facts are once it has opened a section, or null where it has not.
static MAPPED_FACTS: AtomicPtr<SeamFacts> = AtomicPtr::new(std::ptr::null_mut());

/// Which block of this run's facts this process stands in, as its place in `SeamFacts::viewers`, or
/// `NO_BLOCK` while it has claimed none.
static THE_OWN_BLOCK: AtomicUsize = AtomicUsize::new(NO_BLOCK);

/// The one block a run's facts hold on their own is the first: where a block is asked for and none was
/// claimed, which is every test and every run that draws its own previews (see `THE_OWN_BLOCK`).
const NO_BLOCK: usize = usize::MAX;

/// The handle to this run's section, kept open for the life of the process.
///
/// **A view does not keep the name; the handle does.** The section is backed by the pagefile — no file
/// behind it — and an object of that kind is deleted the moment its last handle is closed, whatever views of
/// it are still mapped. A run that closed the handle would go on reading and writing the very same pages, so
/// nothing would look wrong from inside it, while the name every other process is told to open had gone: a
/// viewer cannot join, draws nothing at all, and a tray that had already made the rings the road publishes a
/// whole session of hovers into a section no one can reach (see `app::viewer` and `main`).
///
/// So it is never closed, and it needs no more than that: the last handle going is the run ending.
static THE_SECTION_HANDLE: AtomicIsize = AtomicIsize::new(0);

/// The facts this process publishes to and reads from: the block it stands in, of the section where
/// there is one and of this process's own copy otherwise.
///
/// Written once, at start-up, before the threads that publish are begun; read on every hook callback
/// and every tick, which is why it is one pointer load and one index and not a lock.
pub(crate) fn the_facts() -> &'static ViewerFacts {
    let run = the_run_facts();
    let own = THE_OWN_BLOCK.load(Ordering::Acquire);

    match run.viewers.get(own) {
        Some(block) => block,
        // Nothing claimed a block and no block is this process's: the run is one process drawing its
        // own previews, and the first block is the one it stands in.
        None => &run.viewers[0],
    }
}

/// The block the hovers of this run are served from: the serving viewer's, and this process's own where
/// it is the one drawing the previews (see `the_viewer_process`).
///
/// **It is the answer to every question about a preview under the pointer**, and the facts a `Fact`
/// names below are read and written in it: an asker inside a viewer is answered with its own block,
/// because `the_viewer_process` is that process's own pid where no viewer was noted — so a viewer that
/// has become a window of its own still draws, wheels and keys its own preview and only stops being
/// asked what the pointer is on. A serving viewer whose process has died answers nothing here: the run
/// falls back to its own live block at rest rather than reading the dead viewer's last hover and key
/// facts (see `owner_is_alive`).
fn the_serving_facts() -> &'static ViewerFacts {
    let run = the_run_facts();
    if let Some((at, block)) = run.facts_of_at(the_viewer_process()) {
        if owner_is_alive(at, block.owner.load(Ordering::Acquire)) {
            return block;
        }
    }
    the_facts()
}

/// How long a block's owner liveness answer is reused before the process is asked again.
const OWNER_ALIVE_FOR_MS: u64 = 500;

/// One cached liveness answer per viewer block, packed: owner pid in the low 32 bits, the answer in
/// bit 32, and the low 31 bits of the tick it was checked at above that.
static OWNER_ALIVE_CACHE: [AtomicU64; SEAM_VIEWERS] = [const { AtomicU64::new(0) }; SEAM_VIEWERS];

/// Whether the process `owner` that claimed `at` is still running.
///
/// A viewer that ends normally releases its block at rest; a viewer that crashes leaves its block
/// claimed with every last fact it published (see `SeamFacts::blocks`). The check is one `OpenProcess`
/// and `GetExitCodeProcess` into the caller's own stack, no lock and no allocation, so a hook callback
/// may ask it; this process's own pid is answered without a syscall. A refused open is conservatively
/// read as alive (see `engine_processes::is_running`).
///
/// **The answer is cached per block for `OWNER_ALIVE_FOR_MS`**, because `the_pin_is_up`,
/// `the_serving_facts` and the rest of the hook's tick ask it several times a second even while the
/// machine is idle: the cache keeps that to one process query per live block per half second and no
/// query at all for the rest.
fn owner_is_alive(at: usize, owner: u32) -> bool {
    if owner == 0 || owner == CLAIMING_OWNER {
        return false;
    }
    if owner == std::process::id() {
        return true;
    }

    let now = tick_millis() & 0x7fff_ffff;
    if let Some(slot) = OWNER_ALIVE_CACHE.get(at) {
        let packed = slot.load(Ordering::Relaxed);
        let cached_owner = packed as u32;
        let checked = (packed >> 33) & 0x7fff_ffff;
        if cached_owner == owner && now.wrapping_sub(checked) & 0x7fff_ffff < OWNER_ALIVE_FOR_MS {
            return packed & (1 << 32) != 0;
        }
    }

    let alive = crate::app::engine_processes::is_running(owner);
    if let Some(slot) = OWNER_ALIVE_CACHE.get(at) {
        slot.store(
            u64::from(owner) | (u64::from(alive) << 32) | (now << 33),
            Ordering::Relaxed,
        );
    }
    alive
}

/// The blocks of this run a question about the pin, or about a key of the pin's, is asked of: every one
/// standing, or the one block of a process that is itself a viewer.
///
/// **A pin is one window of this run wherever it stands**, so the tray asks every block before it
/// answers that no pin is up, that no button is under the press or that the foreground is no pin's. A
/// viewer asks about its own window and no other, which is why it is answered with its own block alone.
/// A block whose owner has gone is not standing and is skipped (see `owner_is_alive`).
fn asked_blocks() -> [Option<&'static ViewerFacts>; SEAM_VIEWERS] {
    the_run_facts().blocks(the_facts(), this_process_is_a_viewer())
}

/// Whether this process is one of the run's viewers rather than the run itself: it joined a section a
/// tray had opened, rather than opening one (see `join_the_seam_section`).
fn this_process_is_a_viewer() -> bool {
    THE_RUN.load(Ordering::Acquire) != 0
}

/// The run's facts: the section where this process has opened or joined one, this process's own copy
/// otherwise.
///
/// Written once, at start-up, before the threads that publish are begun; read on every hook callback
/// and every tick, which is why it is one pointer load and not a lock.
fn the_run_facts() -> &'static SeamFacts {
    let mapped = MAPPED_FACTS.load(Ordering::Acquire);
    if mapped.is_null() {
        return &LOCAL_FACTS;
    }

    // Safety: the pointer is set once, from a view this process mapped and never unmapped, and the
    // section is a whole `SeamFacts` written through `SeamFacts` and nothing else.
    unsafe { &*mapped }
}

/// Claim a block of this run's facts for this process, and answer it (see `SeamFacts::claim_a_block`).
fn claim_a_block() -> Option<&'static ViewerFacts> {
    let at = the_run_facts().claim_a_block(std::process::id())?;
    THE_OWN_BLOCK.store(at, Ordering::Release);
    Some(&the_run_facts().viewers[at])
}

/// Give this process's block of the run's facts back at rest: a viewer that is ending resets what it
/// published and clears its owner, so the next viewer claims this block again and no dead block keeps
/// a stale pin box, key owner or handle standing in `asked_blocks()`.
///
/// **The block index is left in `THE_OWN_BLOCK`**: a thread that still touched the facts while the
/// process ends writes into this at-rest block and not into the run's first block, which is the
/// fallback for a process with no block of its own.
pub(crate) fn release_this_block() {
    let at = THE_OWN_BLOCK.load(Ordering::Acquire);
    let Some(block) = the_run_facts().viewers.get(at) else {
        return;
    };
    if block.owner.load(Ordering::Acquire) != std::process::id() {
        return;
    }

    // Reset before releasing, so no viewer claims the slot while its old facts are still in it.
    block.reset();
    block.owner.store(0, Ordering::Release);
}

/// Whether a viewer begun now could stand in the run's facts (see `SeamFacts::a_block_can_be_had`).
pub(crate) fn a_block_can_be_had() -> bool {
    the_run_facts().a_block_can_be_had()
}

/// What one of a test's two temporary blocks held before it was stood up.
#[cfg(test)]
#[derive(Clone, Copy)]
struct BlockSnapshot {
    at: usize,
    owner: u32,
    pin_up: bool,
    pin_window_box: u64,
    pin_button: u64,
    bubble: isize,
    menu: isize,
    pin_keys_owner: u64,
    pin_keys_video: u64,
    preview_hover: u32,
}

/// What a test's two temporary blocks held before it stood them up, put back when the guard goes.
#[cfg(test)]
struct TwoBlocksPutBack {
    saved: [BlockSnapshot; 2],
}

#[cfg(test)]
impl BlockSnapshot {
    fn of(facts: &SeamFacts, at: usize) -> Self {
        let block = &facts.viewers[at];
        Self {
            at,
            owner: block.owner.load(Ordering::Acquire),
            pin_up: block.pin_up.load(Ordering::Acquire),
            pin_window_box: block.pin_window_box.load(Ordering::Acquire),
            pin_button: block.pin_buttons[0].load(Ordering::Acquire),
            bubble: block.pin_bubble_hwnd.load(Ordering::Acquire),
            menu: block.pin_menu_hwnd.load(Ordering::Acquire),
            pin_keys_owner: block.pin_keys_owner.load(Ordering::Acquire),
            pin_keys_video: block.pin_keys_video.load(Ordering::Acquire),
            preview_hover: block.preview_hover.load(Ordering::Acquire),
        }
    }
}

#[cfg(test)]
impl Drop for TwoBlocksPutBack {
    fn drop(&mut self) {
        let facts = the_run_facts();
        for saved in self.saved {
            let block = &facts.viewers[saved.at];
            block.owner.store(saved.owner, Ordering::Release);
            block.pin_up.store(saved.pin_up, Ordering::Release);
            block
                .pin_window_box
                .store(saved.pin_window_box, Ordering::Release);
            block.pin_buttons[0].store(saved.pin_button, Ordering::Release);
            block.pin_bubble_hwnd.store(saved.bubble, Ordering::Release);
            block.pin_menu_hwnd.store(saved.menu, Ordering::Release);
            block
                .pin_keys_owner
                .store(saved.pin_keys_owner, Ordering::Release);
            block
                .pin_keys_video
                .store(saved.pin_keys_video, Ordering::Release);
            block
                .preview_hover
                .store(saved.preview_hover, Ordering::Release);
        }
    }
}

/// Stand two blocks for a test: block 0 is a dead viewer's block with a stale pin box, stale button
/// and stale bubble/menu handles and no `PIN_UP`; block 1 is the live pin's block with `PIN_UP` set,
/// its box in `live_box` and nothing else pretending to be a standing window. Both are put back as
/// they were when the guard goes.
#[cfg(test)]
pub(crate) fn with_a_stale_block_and_a_live_pin<R>(
    stale_box: (i32, i32, i32, i32),
    live_box: (i32, i32, i32, i32),
    body: impl FnOnce() -> R,
) -> R {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let _the_section_is_mine = THE_ONE_SECTION
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let facts = the_run_facts();
    let saved = std::array::from_fn(|at| BlockSnapshot::of(facts, at));
    let _put_back = TwoBlocksPutBack { saved };

    facts.viewers[0].owner.store(0x00DE_AD01, Ordering::Release);
    facts.viewers[0].pin_up.store(false, Ordering::Release);
    facts.viewers[0]
        .pin_window_box
        .store(pack_a_box(Some(stale_box)), Ordering::Release);
    facts.viewers[0].pin_buttons[0].store(pack_a_box(Some(stale_box)), Ordering::Release);
    facts.viewers[0]
        .pin_bubble_hwnd
        .store(0x1B0B, Ordering::Release);
    facts.viewers[0]
        .pin_menu_hwnd
        .store(0x1A0A, Ordering::Release);

    facts.viewers[1]
        .owner
        .store(std::process::id(), Ordering::Release);
    facts.viewers[1].pin_up.store(true, Ordering::Release);
    facts.viewers[1]
        .pin_window_box
        .store(pack_a_box(Some(live_box)), Ordering::Release);
    facts.viewers[1].pin_buttons[0].store(NO_REGION, Ordering::Release);
    facts.viewers[1]
        .pin_bubble_hwnd
        .store(0x2B0B, Ordering::Release);
    facts.viewers[1]
        .pin_menu_hwnd
        .store(0x2A0A, Ordering::Release);

    body()
}

/// Count one press of the pin key, in every block the run has standing: what a press means is each
/// window's own, so the tray counts it for all of them and only the blocks a viewer stands in (see
/// `PIN_PRESSES`).
///
/// **The press is numbered before it is counted, and the hook's wait is woken.** A cold press with
/// nothing hovered is answered with the file under the pointer by the hook loop, and the preview loop
/// waits for that answer before taking the name (see `PIN_PRESS_SEQ` and `PIN_PRESS_ANSWERED_SEQ`):
/// the number going up first is what makes a drained press one the answer can be compared with, and
/// the wake is what lets a held-back hook sleep between presses rather than poll for one.
///
/// A caller that has the press's own point and foreground answer in hand counts it with
/// `note_a_pin_press_at`; this one reads the pointer and the foreground here.
#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn note_a_pin_press() {
    let mut point = windows::Win32::Foundation::POINT::default();
    let point =
        if unsafe { windows::Win32::UI::WindowsAndMessaging::GetCursorPos(&mut point) }.is_ok() {
            (point.x, point.y)
        } else {
            (0, 0)
        };
    note_a_pin_press_at(point, crate::shell::explorer_hook::is_foreground_explorer());
}

/// Count one press of the pin key with the snapshot of the moment it was pressed (see
/// `PIN_PRESS_SEQ` and `PinPressSnapshot`): the keyboard/mouse choice, whether a supported listing
/// was in front, the point it was pressed at, and the wheel count when it was counted.
///
/// **The snapshot is written before the press is numbered, and the number goes up last.** A cold
/// press is answered a tick later, and a fast scroll or mouse move between the press and that tick
/// must not flip the choice or swap the row the press named: the reader that sees the new number
/// sees the snapshot of the press that number belongs to (see `pin_press_snapshot`). The press is
/// then counted in every standing block and the hook's wait is woken, as `note_a_pin_press` does.
pub(crate) fn note_a_pin_press_at(point: (i32, i32), explorer_fg: bool) {
    PIN_PRESS_KEYBOARD_LAST.store(keyboard_was_the_last_action(), Ordering::Release);
    PIN_PRESS_EXPLORER_FG.store(explorer_fg, Ordering::Release);
    PIN_PRESS_POINT.store(pack_point(point), Ordering::Release);
    PIN_PRESS_WHEEL_TICK.store(wheel_ticks_seen(), Ordering::Release);
    PIN_PRESS_HAS_SNAPSHOT.store(true, Ordering::Release);
    PIN_PRESS_SEQ.fetch_add(1, Ordering::Release);
    count_a_pin_press_in(asked_blocks());
    wake_tray();
}

/// The press-time facts one counted pin-key press carries (see `note_a_pin_press_at`).
#[derive(Clone, Copy, Default, PartialEq, Eq, Debug)]
pub(crate) struct PinPressSnapshot {
    pub(crate) keyboard_last: bool,
    pub(crate) explorer_fg: bool,
    pub(crate) point: (i32, i32),
    pub(crate) wheel_tick: u64,
    pub(crate) has_snapshot: bool,
}

/// The snapshot of the last counted pin-key press (see `note_a_pin_press_at`).
///
/// The reader has already loaded `PIN_PRESS_SEQ` with `Acquire` (see `pin_press_seq`), so the
/// snapshot fields, written before the number went up with `Release`, are the press that number
/// names.
pub(crate) fn pin_press_snapshot() -> PinPressSnapshot {
    PinPressSnapshot {
        keyboard_last: PIN_PRESS_KEYBOARD_LAST.load(Ordering::Acquire),
        explorer_fg: PIN_PRESS_EXPLORER_FG.load(Ordering::Acquire),
        point: unpack_point(PIN_PRESS_POINT.load(Ordering::Acquire)),
        wheel_tick: PIN_PRESS_WHEEL_TICK.load(Ordering::Acquire),
        has_snapshot: PIN_PRESS_HAS_SNAPSHOT.load(Ordering::Acquire),
    }
}

/// Note a pick click the mouse hook saw: the point it landed at and whether it landed outside this
/// app's own windows (see `wheel_input::wheel_hook_proc`).
///
/// The point and the side are written before the ticket is bumped, so a reader that sees the new
/// ticket sees the click they belong to (see `click_ticket`, `click_point` and
/// `click_outside_ours`).
pub(crate) fn note_a_click(point: (i32, i32), outside_ours: bool) {
    CLICK_POINT.store(pack_point(point), Ordering::Release);
    CLICK_OUTSIDE_OURS.store(outside_ours, Ordering::Release);
    CLICK_TICKET.fetch_add(1, Ordering::Release);
}

/// The ticket of the last pick click the mouse hook counted (see `note_a_click`).
pub(crate) fn click_ticket() -> u64 {
    CLICK_TICKET.load(Ordering::Acquire)
}

/// The point the last pick click landed at (see `note_a_click`).
pub(crate) fn click_point() -> (i32, i32) {
    unpack_point(CLICK_POINT.load(Ordering::Acquire))
}

/// Whether the last pick click landed outside this app's own windows (see `note_a_click`).
pub(crate) fn click_outside_ours() -> bool {
    CLICK_OUTSIDE_OURS.load(Ordering::Acquire)
}

/// Pack a screen point into one word: the x coordinate in the low half, the y in the high half.
fn pack_point(point: (i32, i32)) -> u64 {
    (point.0 as u32 as u64) | ((point.1 as u32 as u64) << 32)
}

/// The point `packed` holds (see `pack_point`).
fn unpack_point(packed: u64) -> (i32, i32) {
    ((packed as u32) as i32, ((packed >> 32) as u32) as i32)
}

/// Count one press of the pin key in `blocks` (see `note_a_pin_press`).
fn count_a_pin_press_in(blocks: [Option<&'static ViewerFacts>; SEAM_VIEWERS]) {
    for block in blocks.iter().flatten() {
        PIN_PRESSES.in_block(block).fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// Ask the pin to come down, in every block the run has standing: the pin is one window of the run's
/// wherever it stands, and only the viewer holding it acts on this (see `PIN_END_REQUESTED`).
pub(crate) fn ask_the_pin_to_come_down() {
    ask_the_pin_to_come_down_in(asked_blocks());
}

/// Ask the pin to come down in `blocks` (see `ask_the_pin_to_come_down`).
fn ask_the_pin_to_come_down_in(blocks: [Option<&'static ViewerFacts>; SEAM_VIEWERS]) {
    for block in blocks.iter().flatten() {
        PIN_END_REQUESTED
            .in_block(block)
            .store(true, Ordering::Release);
    }
}

/// Ask the pin's menu to come down, in every block the run has standing (see
/// `PIN_MENU_DISMISS_REQUESTED`).
pub(crate) fn ask_the_pin_menu_to_come_down() {
    for block in asked_blocks().iter().flatten() {
        PIN_MENU_DISMISS_REQUESTED
            .in_block(block)
            .store(true, Ordering::Release);
    }
}

/// A standing pin was asked to be taken up again on `path` through a hover of it, starting
/// in the document mode `full` says — a document pin switching between Chromium's viewer and
/// the single page this app draws itself, from its own menu, for that pin alone and with the
/// setting it started from left standing (see `pin_bubble::switch_document_mode`).
///
/// **This process's own slot rather than a block in the shared facts**: the ask is made by the
/// pin's own window, which stands in the process that draws it, and the loop that answers it is
/// that same process's — a path is also more than a fact's fixed room carries, and no other
/// process has a use for the file. The loop takes it on its next tick and ends the pin through
/// the same road its own close button takes, then promotes the hover it raises for the file
/// back into a pin (see `take_the_repin_ask` in the preview loop).
static PIN_REPIN_ASKED: Lazy<Mutex<Option<(PathBuf, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Ask for the standing pin on `path` to be taken up again through its hover, starting in the
/// document mode `full` (see `PIN_REPIN_ASKED`).
pub(crate) fn ask_for_a_repin(path: PathBuf, full: bool) {
    if let Ok(mut asked) = PIN_REPIN_ASKED.lock() {
        *asked = Some((path, full));
    }
}

/// The file a standing pin was asked to be taken up again on, and the document mode its
/// take-up starts in, cleared on read (see `PIN_REPIN_ASKED`).
pub(crate) fn take_the_repin_ask() -> Option<(PathBuf, bool)> {
    PIN_REPIN_ASKED
        .lock()
        .ok()
        .and_then(|mut asked| asked.take())
}

/// Open the shared section this run's facts live in, and publish into that from here on.
///
/// **The section is named for this run, pid and all** (see `the_seam_name`), so a second run opens one of
/// its own rather than reading this one's hovers, and nothing is torn down when it ends: the section goes
/// with the last view of it.
///
/// Called once, at start-up, before the threads that publish are begun. It answers whether a section was
/// had: a run without one has nothing a second process could read, and is therefore a run that draws its
/// own previews (`main` is where that is decided). Nothing else here is a condition for a run to work — a
/// section that could not be made leaves `the_facts` on this process's own copy, which is what every test
/// and every run before the split used.
pub(crate) fn open_the_seam_section() -> bool {
    // The two events the messages are announced on exist before the viewer does, so neither side ever
    // makes one the other has already waited on: a named event is one object whichever process asked for
    // it first, and all that matters is that it exists before the first send signals it. The readiness
    // event is not one of them: it is named for the viewer that sets it, and is made by whichever side
    // asks for it first (see `preview_ready_event`).
    let _ = preview_channel_event();
    let _ = tray_channel_event();
    let _ = config_changed_event();

    let Some(facts) = a_section_of_this_run() else {
        return false;
    };
    MAPPED_FACTS.store(facts, Ordering::Release);
    // A run with a section stands in a block of it, and this is the first block claimed there: the one
    // the tray stands in until a viewer of its own claims the next (see `claim_a_block`).
    let _ = claim_a_block();
    true
}

/// Join the section the tray app opened, and publish into that from here on.
///
/// **A viewer never makes one.** The name carries the tray's pid, which is the one thing a viewer is told
/// on its command line (see `the_seam_name`), and a section made here instead of mapped would be a second
/// copy of the facts with nothing publishing into it: two sides reading boxes that were never written.
/// Answers whether the tray's section was found; a viewer that cannot find one has nothing to read and
/// nothing to be told, and stops rather than standing as a process that draws nothing.
///
/// Called once, at the start of a viewer, before any thread of it that publishes is begun.
pub(crate) fn join_the_seam_section(tray: u32) -> bool {
    THE_RUN.store(tray, Ordering::Release);
    // The events beside the section: asked for here so that a send which finds nobody waiting yet is still
    // a signal on the object the other side will read. The readiness event is this process's own and is
    // made where it is set (see `preview_ready_event` and `note_the_preview_loop_is_up`).
    let _ = preview_channel_event();
    let _ = tray_channel_event();
    let _ = config_changed_event();

    let name = the_seam_name("");
    let size = size_of::<SeamFacts>();

    // Safety: opening by name a section this run's own tray made, for read and write. Nothing is created
    // here, and a name nothing holds is answered as an error rather than as an empty section.
    let Ok(mapped) =
        (unsafe { OpenFileMappingW(FILE_MAP_ALL_ACCESS.0, false, PCWSTR(name.as_ptr())) })
    else {
        return false;
    };

    // Safety: a whole view of the section the handle names.
    let view = unsafe { MapViewOfFile(mapped, FILE_MAP_ALL_ACCESS, 0, 0, size) };
    // The handle is kept rather than closed, for the reason the creator keeps its own (see
    // `THE_SECTION_HANDLE`).
    THE_SECTION_HANDLE.store(mapped.0 as isize, Ordering::Release);
    if view.Value.is_null() {
        return false;
    }

    MAPPED_FACTS.store(view.Value.cast::<SeamFacts>(), Ordering::Release);
    // The block this viewer draws in, claimed before any thread of it that publishes is begun: a block
    // another viewer of the run already stands in is not one this one may write (see `claim_a_block`).
    if claim_a_block().is_some() {
        return true;
    }

    // Said out loud rather than only answered: a viewer that stops here draws nothing at all, and a run
    // whose blocks are all stood in has no room for the previews it keeps asking for.
    eprintln!("seam: every block of the run's facts is stood in; this viewer stops");
    false
}

/// This run's section, mapped and written with the at-rest facts, or `None` where there is none to be had.
///
/// What it holds is one `SeamFacts`, atoms and two rings, so a viewer built with this run agrees about
/// where a field starts and reads a fact in one load. The creator writes the at-rest facts into it before
/// anything is told where it is, which is what makes a box that was never published read as no box rather
/// than as one at the origin.
fn a_section_of_this_run() -> Option<*mut SeamFacts> {
    let name = the_seam_name("");
    let size = size_of::<SeamFacts>();

    // Safety: a section backed by the pagefile, named for this run and sized to one `SeamFacts`; no
    // security descriptor, which is this user's own access, and no handle of an existing file.
    let Ok(mapping) = (unsafe {
        CreateFileMappingW(
            INVALID_HANDLE_VALUE,
            None,
            PAGE_READWRITE,
            0,
            size as u32,
            PCWSTR(name.as_ptr()),
        )
    }) else {
        return None;
    };

    // Safety: a whole view of the section just made, mapped read and write for this process.
    let view = unsafe { MapViewOfFile(mapping, FILE_MAP_ALL_ACCESS, 0, 0, size) };
    // **The handle is kept rather than closed, and the name goes with it** (see `THE_SECTION_HANDLE`).
    THE_SECTION_HANDLE.store(mapping.0 as isize, Ordering::Release);
    if view.Value.is_null() {
        return None;
    }

    let facts = view.Value.cast::<SeamFacts>();
    // Safety: the view is the whole of a `SeamFacts`, freshly mapped, and nothing else has been told
    // where it is yet, so writing the at-rest facts into it cannot race a reader.
    //
    // shortcut: the section exists the moment it is made and the facts are written a call later, so a
    // reader that found the name in that window would read zeroes; nothing does, because this runs before
    // any thread of this process is begun. Upgrade to a section nothing may name until it is written if a
    // second process ever opens one while the first is still starting.
    unsafe {
        facts.write(SeamFacts::new());
    }

    Some(facts)
}

/// One published fact, named rather than kept: which field of a block it is, asked of the block the
/// hovers are served from (see `ViewerFacts` and `the_serving_facts`).
///
/// It is a function from a block to a field, so a handle cannot name a field that is not there and
/// cannot name one of another type — the compiler checks both, and there is no index to be got wrong at
/// run time. What the indirection costs is one cached load and one predicted call, which is what a hook
/// callback can afford: the atomics themselves are the atomics they were, and a handle is used exactly
/// as the static it replaced was, by dereferencing to it.
///
/// **Which block a handle answers with is the whole of what a fact is about.** A handle reads and writes
/// the block the hovers are served from, which is the asker's own block inside a viewer (see
/// `the_serving_facts`); the facts a caller needs of *any* window of the run — a pin, wherever it
/// stands — are asked of `asked_blocks` instead, and the ones a hook asks of one particular window are
/// read through `in_block`.
pub(crate) struct Fact<T: 'static> {
    home: fn(&'static ViewerFacts) -> &'static T,
}

impl<T: 'static> Fact<T> {
    const fn of(home: fn(&'static ViewerFacts) -> &'static T) -> Self {
        Self { home }
    }

    /// This field of the block `block` is, for a caller that has settled which window's fact it means —
    /// a notch's, turned in a box one viewer published, or a key's, whose caret one viewer holds (see
    /// `PublishedRegion::the_block_over` and `the_pin_of_the_window`).
    pub(crate) fn in_block(&self, block: &'static ViewerFacts) -> &'static T {
        (self.home)(block)
    }
}

impl<T: 'static> Deref for Fact<T> {
    type Target = T;

    fn deref(&self) -> &T {
        (self.home)(the_serving_facts())
    }
}

/// One fact of the run's own rather than of a window's, named rather than kept: which field of `SeamFacts`
/// it is (see `ViewerFacts` for why a field is named at all).
///
/// It is a type of its own rather than a `Fact` because what it names is not in a block: a count here is
/// kept once for the run, and a handle that could name a field of either would be a handle whose reader
/// cannot tell which window's answer it is about to be given.
pub(crate) struct RunFact<T: 'static> {
    home: fn(&'static SeamFacts) -> &'static T,
}

impl<T: 'static> RunFact<T> {
    const fn of(home: fn(&'static SeamFacts) -> &'static T) -> Self {
        Self { home }
    }
}

impl<T: 'static> Deref for RunFact<T> {
    type Target = T;

    fn deref(&self) -> &T {
        (self.home)(the_run_facts())
    }
}

#[derive(Clone)]
pub(crate) enum PreviewMessage {
    /// A preview of the file the pointer hovers, opened from the cursor it was
    /// hovered at.
    ///
    /// The region that comes with it is what the `Avoid` setting measured off the
    /// hovered item — its name, and the columns beside it at `Avoid Details` — which
    /// the placement is kept off at either way of avoiding, and whether that region is
    /// a column of the item's view, which decides *how* a placement is kept off it: a
    /// column is stepped off to one of its sides, an item's own text in whichever
    /// direction asks the least. See `AvoidRegion` and `avoiding_text`. It is `None`
    /// when the setting is off, when the view reported no text for the item, or when
    /// the walk found no item at the cursor.
    Show(PathBuf, i32, i32, Option<AvoidRegion>),
    /// A preview of the focused item, whose box comes with it, and the region the
    /// `Avoid` setting keeps it off — the item's own text, or the name alone, or the
    /// column the name sits in, depending on the way the setting is on. That region is
    /// where its preview is placed from as well as what it is kept off, the way a
    /// hovered item's is, for an item that draws its text as a row of its view: the
    /// last field says whether it does, read off the item's own text by the hook (see
    /// `explorer_hook::ItemText`). See `compute_keyboard_layout`.
    ShowKeyboard(PathBuf, i32, i32, i32, i32, Option<ScreenRegion>, bool),
    Hide,
    Refresh,
    /// A preview type was switched on or off. Only a preview whose own kind is
    /// now off is rebuilt, and it is rebuilt from the hover it came from, so it
    /// goes away on the spot rather than at the next pointer move.
    RefreshTypes,
    /// A switch that ends the engines behind a kind of preview has been turned off, in the
    /// tray's `Preview Types` submenu or by the engine choice moving to LibreOffice.
    ///
    /// The processes are the viewer's: it started them, they are its children, and only it can
    /// end them. The tray asks rather than reaching into a process that has no engine in it (see
    /// `office_render::stop_engines`).
    StopEngines,
    /// The page the browser engine is drawing has been switched off — the `Render HTML` row, or
    /// the `Text` kind that page rides — and comes down with the switch it was asked for by.
    ///
    /// Only the viewer can take it down: the page is a window of its engine, and whether it is a
    /// hover's page or a pin's is a question about what is on its screen (see `hide_html_page`).
    HideHtmlPage,
    /// A disk or memory budget for what previews leave behind has been made smaller, and what is
    /// over the new one goes now rather than at the next render that happens to pass through a
    /// cache.
    ///
    /// The folders are the machine's, but what may not be given up is not: a page a hover is
    /// waiting for is held by the viewer, and a trim that ran in the tray would see no page held
    /// at all and give up the very one on its way (see `document_cache::trim_now`).
    TrimCaches,
    /// Nothing is hovered and no pin is up: a player that outlived the hover it was started for
    /// is ended, which is a question only the process that spawned it can answer — the pid is
    /// that process's own record (see `ffplay_window::kill_stray_video_process`).
    KillStrayPlayer,
    /// The pin key was pressed while a preview was on screen: what is up becomes a
    /// window of its own — captioned, movable, always on top — and the hover machinery
    /// stays quiet behind it until it is closed. The rect is the box the preview is
    /// already in, so nothing about the picture moves when it is pinned.
    ///
    /// The same message installs the file a pin that is up is shown next, and `arriving` says
    /// which of the two it is: the take-up out of a hover is the pin *arriving*, and it comes
    /// with no pin standing because that is what arriving is, while a file stepping onto a pin
    /// that is up is one the pin can have ended before the install landed — the watchdog ends a
    /// pin from a thread of its own (see `pin_lifecycle::the_pin_takes_the_file_up`).
    Pin {
        path: PathBuf,
        rect: ScreenRegion,
        arriving: bool,
    },
    /// The pin key was pressed with no preview on screen to take up: the Explorer hook named the file under
    /// the pointer, and the pin comes up cold on it.
    ///
    /// **It is not a hover, and it is not a pick of the listing's.** `preview_enabled` off is a run with no
    /// hovers at all, and the pin key in one is the user naming a file: the pin is measured and built here
    /// from nothing, where every other take-up is built from a preview that is already on screen (see
    /// `PreviewMessage::Pin` and `take_up_a_cold_pin`). The box is measured beside the hand as the loop reads
    /// it, which is the reading every placement is made at.
    PinCold {
        path: PathBuf,
    },
    /// The pinned window was given another box — maximized, restored, or resized by an
    /// edge — and the media in it is laid out again for that box. It is the same
    /// question a hover asks, with the box already answered.
    PinBox(ScreenRegion),
    /// The file the user picked while a preview was pinned, which the pin is asked to show
    /// instead of the one it has: the window keeps its place and its size, and the media in it
    /// becomes the new file's, fitted to the box the pin already has (see `Pin Mode → Update
    /// Preview`). The Explorer hook sends it — for a click, for a key, and — where the setting
    /// asks for it — for the pointer settling on another file (see `update_pinned_preview`).
    PinUpdate(PathBuf),
    /// A press landed on the listing behind the pin, before the file it picked is known: the
    /// click activates the listing, which puts it over the pin for as long as the shell takes to
    /// answer for the file, so the pin comes forward here rather than after that answer. `window`
    /// is the frame of the listing the press was made in, and it travels because the activation
    /// that lands after this loop reads the press is *that* window being put over the pin: the
    /// answer to it is asked of the window, not of whatever is in front by then (see
    /// `PinFrontOwed`). The answer is a [`PinUpdate`](Self::PinUpdate); a press that names no file
    /// is put back behind the listing by [`PinNoPick`](Self::PinNoPick) (see
    /// `press_pinned_preview`).
    PinPress {
        window: isize,
    },
    /// A press that was read as a pick named no file — a folder, a file no kind previews, the gap
    /// between the rows, the toolbar above them — and the pin goes back behind the window the press
    /// was made in, which is the frame `window` names: the foreground is still the window the user
    /// came from where the click has not been dispatched yet. What the press above raised is undone
    /// here; a pick that lands after it still raises the pin again (see
    /// `pin_press_was_not_a_pick`).
    PinNoPick {
        window: isize,
    },
    /// Whether the pin key is watched was changed in the tray, or previews themselves
    /// were turned off. A pin on screen is ended here rather than left as a window
    /// nothing would ever take down again.
    PinChanged,
    /// One of the tray's two `Volume` rows was moved, and the one it is: the film's half or
    /// the sound's. A pin already playing at a level of its own is told the new one here,
    /// on the thread its player belongs to, rather than being left at what it was taken up
    /// at (see `publish_tray_volume`).
    TrayVolume {
        audio: bool,
    },
    /// The tray's `Text → Font Size` row was picked, and the size it names. A pin already showing a
    /// page is put to that size on the thread the page is drawn on — the reader's own size on it
    /// given up, the way closing the pin gives it up — while a hover of a page is rebuilt from its
    /// own load at the new size and is owed nothing here (see `set_text_font_scale` and
    /// `redraw_pinned_page`).
    TrayTextSize {
        percent: u32,
    },
    /// A setting the tray wrote, which a preview reads when it begins, has landed in `config.ini`:
    /// this process's own copy of the file is brought up to date now rather than at its watch's next
    /// look.
    ///
    /// Every setting a hover reads is read from this process's `CONFIG`, and in a run with a viewer
    /// that is the viewer's copy of a file the tray has just written — kept current by the tray's
    /// config watcher and published as a generation bump (see `watch_the_configuration`). A hover
    /// arriving before the viewer loop's next turn is laid out by the value the row replaced: the
    /// first preview after a `Scaling` row was clicked was drawn at the old share and the second at
    /// the new one, which is what this message is for. Nothing on screen is rebuilt — a preview
    /// already up keeps the placement it was opened with, as the rows' own docs say.
    ConfigChanged,
    /// Every probed geometry is given up: the engine choice moved, and a geometry read by FFprobe is
    /// not the geometry a media-engine preview wants, so the next hover probes again. Given up on the
    /// loop because the cache is that side's, and a row moved in the tray is not one that reaches a
    /// preview already up — the box it is being placed by has to stand until the next one begins (see
    /// `forget_video_geometry`).
    ForgetVideoGeometry,
    /// Only the extraction of `path` is kept running, every other one being dropped; `None` drops all
    /// of them. Sent by the tray's `Subtitles` switch, to drop an extraction running for a film no
    /// subtitle will be drawn from (see `keep_extraction_for`).
    KeepExtraction {
        path: Option<PathBuf>,
    },
    /// The render tier is done with a document: a page is waiting in the cache,
    /// or there is no page. The generation is the hover that asked for it, so a
    /// render landing after the pointer has moved on is ignored — the page is
    /// still cached for the next hover either way.
    OfficeRenderReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
    /// A video's probe is done: the geometry is waiting in the cache, or the answer is
    /// that there is none. The generation is the hover that was waiting on it, so a probe
    /// landing after the pointer has moved on is ignored — the answer is held for the next
    /// hover either way (see `video_probe`).
    VideoProbed {
        path: PathBuf,
        generation: u64,
    },
    /// A measure that reads a file is done: the box it answers with is held, or the answer is
    /// that the reader has none for the file — which is not a wait that can be answered, so it
    /// is the one answer a wait comes down on (see `measured_off_the_tick`).
    ///
    /// What was waiting on it is the hover that is on screen, and that is the whole of what
    /// this answer has to be matched to: a box is measured per version of the file, and a hover
    /// of a file whose version has changed is measured again rather than answered with the box
    /// of the version before it.
    MeasureProbed {
        path: PathBuf,
        size: Option<(u32, u32)>,
    },
    /// The planner is done with a question the pin asked — a walk along the folder, or the
    /// name of the program a file would open with. Neither question can be asked on the
    /// thread that draws the pin, so both are asked elsewhere and answered here (see
    /// `PinPlanner`).
    ///
    /// A walk is answered whatever it found: a folder that could not be read and a folder
    /// with nothing in it to step onto are both answers, not the absence of one, so the pin's
    /// arc comes down when they land rather than waiting out a bound (see `answer_pin_job`).
    PinAnswered(PinPlanned),
    /// The band under a pinned sound turned over, so the walk behind it is asked again: how wide
    /// that walk is depends on the band, and nothing else re-reads the mode now that it has changed
    /// (see `pin_playlist::toggle` and `pin_walk::ask_the_walk_again`).
    PinWalkAgain,
    /// The tray's `Restore Pin Mode` row was clicked: the pin that is up is to be brought back over
    /// everything, whatever state it is in — put away as its bubble, minimized into the taskbar, or
    /// left standing behind the program the user moved on to (see `restore_the_pin_from_the_tray`).
    ///
    /// It is a message rather than a call because the pin is the preview thread's: the window it
    /// stands in, the rank it is owed and the caret it is given are all that thread's to ask, and a
    /// tray answering a menu row is not on it.
    PinRestore,
    /// The small subtitle files a film's own tracks were copied into are ready, sent the
    /// moment the extraction's one pass finishes (see `subtitle_files`).
    ///
    /// Only a pinned window acts on it: a pin has its film on screen already, so what the
    /// copy landing changes is what its *next* relaunch is drawn with — the copy is preloaded
    /// for that rather than the picture being changed hands for a subtitle (see
    /// `reload_pinned_subtitles`). A hover is deliberately not begun again under the pointer,
    /// and this message is not for one (see the note on the first hover in
    /// `video_launch::subtitle_filter`).
    VideoSubtitlesReady(PathBuf),
    /// The ImageMagick engine is done with a file: the picture it developed is in hand, or
    /// there is none — a file it cannot read is remembered as one it will not draw. The
    /// generation is the hover that was waiting on it, so a conversion landing after the
    /// pointer has moved on is ignored; the picture itself is held for the hover that asked
    /// either way (see `magick_render_is_due`).
    MagickReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
    /// The PeaZip engine is done with a file: the archive's table of contents is in hand, read
    /// into the listing cache, or there is none — a file it cannot open is remembered as one it
    /// will not list. The generation is the hover that was waiting on it, so a listing landing
    /// after the pointer has moved on is ignored; the listing itself is held under the file's own
    /// key either way, so the next hover of it is a read rather than a launch (see
    /// `peazip_render_is_due`).
    PeazipReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
}

/// The pid this run's seam is named for: this process's own for the tray app, the tray's for a viewer it
/// began. Zero until a run says otherwise, which is what every test and every single-process start is.
static THE_RUN: AtomicU32 = AtomicU32::new(0);

/// The pid this run's seam is named for (see `THE_RUN`).
fn the_run_pid() -> u32 {
    let run = THE_RUN.load(Ordering::Acquire);
    if run != 0 {
        return run;
    }

    // Safety: asks the kernel for this process's own id; nothing is dereferenced.
    unsafe { GetCurrentProcessId() }
}

/// The name a piece of this run's seam is known by, as the UTF-16 the Win32 calls take.
///
/// **The run's own pid is in it, and that is the whole of why two runs never meet.** A kernel object's
/// name belongs to the session rather than to the process, so a fixed one would be one section and one
/// pair of events for every run at once: a second run would open the first one's facts and publish its
/// own hovers into them, and a run a developer left behind would take the place of the user's. A pid is
/// the one thing a run has and no other run has, and the `Local\` prefix keeps even that within the
/// session the run was begun in.
///
/// A viewer is the exception that proves it: it is a process of its own whose facts are the tray's, so it
/// is named for the tray's pid and joins what the tray opened rather than opening anything.
///
/// Nothing outlives the run that made it: a section and an event live exactly as long as the last
/// handle to them, so a run that ends takes its names with it.
fn the_seam_name(suffix: &str) -> Vec<u16> {
    let pid = the_run_pid();
    format!("Local\\rust-hover-preview-seam-{pid}{suffix}")
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect()
}

/// The event the preview channel's sends are announced on, so that a thread waiting for one
/// sleeps on the channel as well as on the message queue.
///
/// The wait the loop does was a wait on the queue alone, polled in eight-millisecond slices
/// because nothing would otherwise wake it: a thread with nothing on screen spent the whole of
/// `IDLE_WAIT_MS` waking to ask an empty channel whether it had anything, several times a
/// second, for the whole life of the process. Signalling this on the send is what lets the
/// wait block on the channel too — so a hover is answered when it is sent rather than at the
/// end of a slice, and an idle loop costs one kernel wait per tick instead of one per slice.
pub(crate) fn preview_channel_event() -> HANDLE {
    // Kept as the number a handle is rather than as the handle, for the reason
    // `NOACTIVATE_WAKE` is: a handle is a raw pointer, and this is shared across threads.
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-preview");
        // Safety: an event with a name of this run's own and no security descriptor, manual-reset,
        // which is what a wait that may be woken several times before it is read wants.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// The event one viewer process's own preview loop waits on, named for that viewer's pid: the
/// wake a window of its own is given (see `this_viewers_wake_event` and `wake_preview_loop`).
///
/// The run's own preview event is the serving viewer's, and a detached window waiting on that one
/// would reset a wake meant for the hovers (see `wait_preview_channel`). Its own is this process's
/// and nobody else's, which is also what lets the tray wake it by name when a key it swallowed is
/// counted into that window's block (see `wake_the_viewer_of`).
fn viewer_wake_event_name(pid: u32) -> Vec<u16> {
    the_seam_name(&format!("-wake-{pid}"))
}

/// This viewer process's own wake event, made once and kept.
fn this_viewers_wake_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = viewer_wake_event_name(std::process::id());
        // Safety: an event of this process's own name and no security descriptor, manual-reset,
        // which is what a wait that may be woken several times before it is read wants.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Make this viewer's own wake event before anything can be asked to wake it: a viewer that has
/// not made it yet would be a name the tray opens and finds nothing under (see `wake_the_viewer_of`).
pub(crate) fn note_the_viewers_wake_event() {
    let _ = this_viewers_wake_event();
}

/// Wake the preview loop of the viewer that owns `block`, where it is not this process's own.
///
/// A command counted into a window of its own is read off the seam by that window's loop, and the
/// run's preview event belongs to the serving viewer: so what is signalled is the event named for
/// the owner's pid (see `viewer_wake_event_name`). A tray-side hook calls this from its low-level
/// callback, so it opens the name only for a block whose owner is not this process and closes it
/// again at once; a key press is a hand's pace and not a loop's.
fn wake_the_viewer_of(block: &'static ViewerFacts) {
    let owner = block.owner.load(Ordering::Acquire);
    if owner == 0 || owner == CLAIMING_OWNER {
        return;
    }
    if owner == std::process::id() {
        wake_preview_loop();
        return;
    }

    let name = viewer_wake_event_name(owner);
    // Safety: a name of this run's own, opened to be signalled and closed again; nothing here is
    // dereferenced.
    unsafe {
        if let Ok(event) = OpenEventW(EVENT_MODIFY_STATE, false, PCWSTR(name.as_ptr())) {
            let _ = SetEvent(event);
            let _ = CloseHandle(event);
        }
    }
}

/// Wake the preview loop where it stands, without a message: what a wheel notch over a pinned
/// picture, or a pin button press, asks for.
///
/// A notch or a press is counted on a hook's own thread — an atomic written there and nothing else —
/// and read by the loop on its next tick, so a loop waiting for a pin is a loop that will not see it
/// until its own wait runs out: `STATIC_PIN_WAIT_MS` rounded up to the system timer's own 15.6 ms
/// tick, which measured 62.2 ms over forty waits, worst 63.7 — four frames of a 144 Hz display, and
/// the whole of what makes a zoom start unevenly. The same wait signalled where the notch is counted
/// came back in 5.4 ms with the signal sent five in. A middle click shorter than that wait would
/// otherwise be lost outright.
///
/// It is the channel's own event rather than one of its own, so nothing new is waited on: the loop is
/// already armed on it, and a signal to an event nobody is waiting on is read by the next wait — it is
/// manual-reset, and reset after the wait rather than at the send (see `wait_preview_channel`).
///
/// **A window of its own is woken on an event of its own.** It has left the room the run's preview
/// event belongs to (see `the_preview_ring_was_left`), so what it waits on is the event named for its
/// own pid (see `this_viewers_wake_event`).
pub(crate) fn wake_preview_loop() {
    if crate::app::detach::is_detached() {
        // Safety: an event created once for this process, signalled: nothing here is dereferenced.
        unsafe {
            let _ = SetEvent(this_viewers_wake_event());
        }
        return;
    }
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(preview_channel_event());
    }
}

/// The event a viewer's main thread waits on for the tray app's graceful shutdown (see
/// `request_shutdown` and `run_a_viewer`).
///
/// Named for the run like the channel events, so the tray process's signal reaches the viewer
/// across the process boundary without a polling loop.
fn preview_shutdown_event() -> HANDLE {
    // Kept as the number a handle is rather than as the handle, for the reason `NOACTIVATE_WAKE`
    // is: a handle is a raw pointer, and this is shared across threads.
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-shutdown");
        // Safety: an event with a name of this run's own and no security descriptor, manual-reset,
        // which is what a signal set before the wait is armed wants.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// The event a viewer's own process sets when it alone is ending (see `wake_the_viewer_exit`).
///
/// Process-local rather than named for the run: a detached window ending itself must not signal
/// the tray's shutdown event, which the fresh viewer begun for the hovers after it waits on too.
fn viewer_exit_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        // Safety: an unnamed event of this process's own, manual-reset.
        unsafe { CreateEventW(None, true, false, None) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Wake this process's viewer main thread because the process is ending (see
/// `app::detach::the_process_may_go`).
pub(crate) fn wake_the_viewer_exit() {
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(viewer_exit_event());
    }
}

/// Block a viewer's main thread until the tray asks the run to shut down or this process ends
/// itself, answering when either event is signalled.
pub(crate) fn wait_for_the_viewer_exit() {
    let handles = [viewer_exit_event(), preview_shutdown_event()];
    if handles.iter().any(|handle| handle.0.is_null()) {
        // An event that could not be created is not one to wait on: a failed wait returns at
        // once, and the loop rechecking its condition would spin. Fall back to the bounded poll
        // this replaces rather than turning the thread.
        std::thread::sleep(std::time::Duration::from_millis(25));
        return;
    }

    // Safety: two events of this run's own, waited on for the stop alone; nothing is dereferenced.
    unsafe {
        let _ = WaitForMultipleObjects(&handles, false, u32::MAX);
    }
}

/// The event the viewer `viewer` sets once its preview loop is running, and the one the tray app waits
/// on before it makes the rings the road (see `app::viewer`).
///
/// **It is named for the viewer and not for the run**, because a run may have more than one of them
/// standing: a viewer whose pin has become a window of its own turns its own loop for the rest of the
/// session, so one manual-reset event of the run's own could not say which of the two answered (see
/// `app::detach`). Whoever asks for the name first makes the object — a name that exists already answers
/// with the object it names, signal and all — and the caller owns the handle: it is closed by the side
/// that asked only to wait on it, and kept for the life of the process by the viewer that sets it, an
/// event whose last handle closes being a name nothing holds (see `note_the_preview_loop_is_up`).
///
/// **It is what keeps a viewer that dies at its start-up from costing the user every preview.** The tray
/// commits to the rings on the strength of a process it has just begun, and a process is begun whether or
/// not it ever stands: without an answer here, a run whose viewer could not join the section would publish
/// every hover of the session into a ring nobody reads, which is a run with no previews at all. So a viewer
/// sets this once its section is joined and its loop is turning, and a tray that does not hear it in time
/// draws the run's previews itself (see `viewer::begin_the_viewer`).
pub(crate) fn preview_ready_event(viewer: u32) -> HANDLE {
    let name = the_seam_name(&format!("-up-{viewer}"));
    // Safety: an event with a name of this run's own and no security descriptor, manual-reset, which is
    // what a signal set before the tray's wait is armed wants.
    unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }.unwrap_or_default()
}

/// Say that this process's preview loop is running: the section is joined, the loop is turning, and every
/// message the tray publishes from here on is one this process reads (see `preview_ready_event`).
pub(crate) fn note_the_preview_loop_is_up() {
    // The handle is kept for the life of this process rather than closed after the signal: a viewer that
    // sets its event and drops it leaves a name nothing holds, and a tray that asked for the name
    // afterwards would make a fresh one and read its own silence as a viewer that never came up (see
    // `preview_ready_event`).
    static READY: Lazy<isize> = Lazy::new(|| preview_ready_event(std::process::id()).0 as isize);

    // Safety: an event of this run's own, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(HANDLE(*READY as *mut core::ffi::c_void));
    }

    // And one line from the side the tray is waiting on, on the trace a run asks for: a run whose previews
    // are missing is told here whether the process that was to draw them ever stood. Only a viewer's rings
    // carry messages in a run that draws in another process, so this is said by a viewer and by nothing
    // else (see `main`).
    if the_rings_carry_messages() && std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: the viewer is up, its preview loop running");
    }
}

/// Whether this process's messages cross the rings rather than the channels its own threads share.
///
/// Set once, at start-up, by whichever side is one of two — the tray app once its viewer is standing, the
/// viewer as it begins — and never moved again: there is no road back, and a run that has no viewer takes
/// the channels from the first moment and keeps them (see `main`). It is where the split is decided, and
/// it is one atomic load for every send and every wait.
static THE_RINGS_CARRY_MESSAGES: AtomicBool = AtomicBool::new(false);

/// Make the rings the road the messages take, in both directions, from here on (see
/// `THE_RINGS_CARRY_MESSAGES`).
pub(crate) fn carry_messages_in_the_rings() {
    THE_RINGS_CARRY_MESSAGES.store(true, Ordering::Release);
}

fn the_rings_carry_messages() -> bool {
    THE_RINGS_CARRY_MESSAGES.load(Ordering::Acquire)
}

/// Whether this run's messages cross the rings at all, which is the road it took at start-up (see
/// `THE_RINGS_CARRY_MESSAGES`). A run that draws its own previews never sends one anywhere, so there is no
/// viewer for it to owe one to.
pub(crate) fn the_rings_are_the_road() -> bool {
    the_rings_carry_messages()
}

/// Whether the preview ring is this process's to read and to write, right now: the rings are the road,
/// and this process is still in the room the ring belongs to.
///
/// It is the second half that moves. A viewer whose pin has become a window of its own leaves the room —
/// every hover the ring carries from then on belongs to the viewer that took its place — and the messages
/// of its own that used to cross go back to being the channel its own threads share (see `app::detach`).
fn the_preview_ring_is_ours() -> bool {
    the_rings_carry_messages() && !crate::app::detach::is_detached()
}

/// Whether this process has left the room the rings belong to: a viewer that has become a window of its
/// own, whose own channel is its road from then on (see `the_preview_ring_is_ours` and
/// `wait_preview_channel`).
fn the_preview_ring_was_left() -> bool {
    the_rings_carry_messages() && crate::app::detach::is_detached()
}

/// Whether this message is one only a viewer drawing something can answer: a hover, the keyboard's hover,
/// or a pin taken up from either.
fn a_show(message: &PreviewMessage) -> bool {
    matches!(
        message,
        PreviewMessage::Show(..) | PreviewMessage::ShowKeyboard(..) | PreviewMessage::Pin { .. }
    )
}

/// Send a message to the preview loop and wake it, so that a wait in progress ends at once.
pub(crate) fn send_preview(message: PreviewMessage) {
    if the_preview_ring_is_ours() {
        // A viewer that has gone is begun again before the show that would have been drawn by nobody is
        // put in the ring (see `app::viewer`).
        if a_show(&message) {
            crate::app::viewer::make_sure_a_viewer_is_standing();
        }

        // A message the ring has no room for is one not carried (see `SeamRing`), and one a slot cannot
        // carry at all was never offered to it. Neither is waited on, and neither is dropped on the floor:
        // both fall to this process's own channel below, where a loop here reads one.
        if let Some(slot) = SeamMessage::of_preview(&message) {
            let carried = the_run_facts().preview_ring.push(slot, "preview");

            // One line per hover and notice put in the ring, on the trace a run asks for: a run whose
            // previews are missing is told here whether the tray ever sent one (see
            // `next_preview_message`). Hovers are a pointer's pace and not a tick's, which is what a line
            // here costs.
            if carried && std::env::var_os("RHP_SEAM_TRACE").is_some() {
                eprintln!("seam: the ring took a message from the tray");
            }

            // **A full ring is not a message to wait on**, because this is called from the Explorer
            // hook's callback and a wait there is Explorer not answering (see `SeamRing`). What a sender
            // can do instead is say it to a loop of its own, where it has one: a viewer's own answer
            // keeps its place in the drain after what the ring already holds, and a tray's, which has no
            // loop, is lost with the trace `push` has already written.
            if !carried {
                send_preview_here(message);
            }

            // Safety: an event of this run's own, signalled: nothing here is dereferenced. Signalled
            // either way: a reader woken by a ring with no room in it drains what it has, which is what
            // makes room for the next.
            unsafe {
                let _ = SetEvent(preview_channel_event());
            }
            return;
        }

        // **A message no slot can carry is one only a process can act on, and it is this one.** The one
        // such message is the pin planner's answer (`PreviewMessage::PinAnswered`): it names a playlist
        // and the spawner behind it, which a fixed slot has no room for. The planner is a thread of the
        // process whose pin it is, and the loop that acts on the answer is that same process's, so its own
        // channel is the road — read beside the ring by `next_preview_message`. Dropped instead, every
        // step the pin's own **Next**/**Previous** took would answer nothing: the arc would turn out
        // `PIN_JOB_GIVEUP` and the pin would never be shown the file it stepped onto.
    }

    // A message this process reads is a message kept; one nothing here reads is a loss, and the one road
    // that can lead here is a name longer than a slot carries sent by a process with no loop of its own —
    // the tray's, where the hover or the pick it names is a preview the viewer never hears (see
    // `with_text` and `SeamMessage::of_preview`).
    if !send_preview_here(message) {
        note_a_name_a_slot_could_not_carry();
    }
}

/// Send a message to this process's own preview loop, on the channel its threads share, and wake it.
///
/// It is the whole of what a run that draws its own previews ever does with a message, and the one road
/// a message no ring slot can carry has (see `send_preview` and `next_preview_message`). The answer is
/// whether a loop of this process will read it, which is whether this process has one.
fn send_preview_here(message: PreviewMessage) -> bool {
    let Ok(sender) = PREVIEW_SENDER.lock() else {
        return false;
    };
    let Some(tx) = sender.as_ref() else {
        return false;
    };

    if tx.send(message).is_err() {
        return false;
    }

    // Signalled after the send rather than before, so an armed wait can only be woken by a message
    // that is already in the channel to be read.
    wake_preview_loop();
    true
}

pub(crate) static PREVIEW_SENDER: Lazy<Mutex<Option<Sender<PreviewMessage>>>> =
    Lazy::new(|| Mutex::new(None));

/// The next preview message waiting, or `None`: off the ring where the two sides are two processes, off
/// this process's channel otherwise — and off that same channel where the ring holds nothing, which is
/// where a message no slot can carry is sent (see `send_preview`).
///
/// It is asked of the same `Receiver` on both roads, so a caller never learns which one answered it: the
/// channel's own reader is the loop, and the three places that read it — the loop's drain, its wait, and
/// the carry a drag is made of — are the whole of what a message is read out of (see
/// `pin_drag::Carry::drain`).
pub(crate) fn next_preview_message(rx: &Receiver<PreviewMessage>) -> Option<PreviewMessage> {
    if the_preview_ring_is_ours() {
        let message = the_run_facts()
            .preview_ring
            .pop()
            .and_then(|slot| slot.as_preview());

        // One line per message the ring hands over, on the trace a run asks for: a hover that was sent and
        // never taken is the difference this line is read against `send_preview`'s. It is a message's pace
        // and not a tick's — the wait calls this on every turn of an idle loop, and a message that is not
        // there costs one `is_some`.
        if message.is_some() && std::env::var_os("RHP_SEAM_TRACE").is_some() {
            eprintln!("seam: the loop took a message off the preview ring");
        }

        if message.is_some() {
            return message;
        }

        // And this process's own channel, which is where a message no slot can carry is sent (see
        // `send_preview`): the pin's planner answers a press in this process and the loop that acts on
        // that answer is this process's, so it is the one road the answer has. The ring is asked first,
        // and a slot a reader could not make a message of is not one: what both roads carry is acted on
        // in the order the loop drains them.
        return rx.try_recv().ok();
    }

    rx.try_recv().ok()
}

/// Wait for a preview message or for window input, whichever comes first.
///
/// This is what makes a pinned window follow the hand at the pointer's own
/// pace rather than at the pace of the repaint: waiting on the message queue instead of on the
/// channel wakes the moment the pointer moves, and costs nothing extra when idle.
///
/// The wait is on two things at once: the message queue, and the channel's own event. The event
/// is what the slicing this used to do was standing in for. A wait that could not see the channel
/// had to wake on a timer to ask it, so `wait_ms` was cut into eight-millisecond slices and each
/// one was a kernel wait followed by a poll of an empty channel — which for a loop with nothing
/// on screen, waiting `IDLE_WAIT_MS`, was a hundred kernel transitions a second for the whole
/// life of the process, doing nothing. A send now signals the event, so the wait ends where the
/// message lands, and an idle loop costs one wait per tick.
///
/// The event is manual-reset and is reset after the wait rather than at the send, which is what
/// makes the arm-then-send race safe: a message that arrived between the poll above and the wait
/// below has already signalled it, so the wait returns at once instead of sleeping through a
/// message that is in the queue.
pub(crate) fn wait_preview_channel(
    rx: &Receiver<PreviewMessage>,
    wait_ms: u64,
) -> Option<PreviewMessage> {
    // A message sent just before the wait is answered without waiting at all.
    if let Some(message) = next_preview_message(rx) {
        return Some(message);
    }

    let event = preview_channel_event();
    let handles = [event];
    if the_preview_ring_was_left() {
        // **A viewer that has become a window of its own is not in the room any more.** The event is the
        // one the viewer that took its place is waiting on, and this wait resets it after the wait — a
        // wake eaten out from under the viewer the hover was meant for. So this process waits on its own
        // wake event and its own message queue alone, and its own channel is still polled below, on
        // whatever the wait hands back (see `this_viewers_wake_event`).
        let wake = this_viewers_wake_event();
        let handles = [wake];
        // Safety: a wait on an event of this process's own and this thread's message queue for a
        // bound; nothing here is dereferenced.
        unsafe {
            let _ = MsgWaitForMultipleObjectsEx(
                Some(&handles),
                wait_ms as u32,
                QS_ALLINPUT,
                MWMO_INPUTAVAILABLE,
            );
            let _ = ResetEvent(wake);
        }
    } else {
        // Safety: an event of this run's own, waited on for a bound and reset after the wait, which is what
        // makes the arm-then-send race safe; nothing here is dereferenced.
        unsafe {
            let _ = MsgWaitForMultipleObjectsEx(
                Some(&handles),
                wait_ms as u32,
                QS_ALLINPUT,
                MWMO_INPUTAVAILABLE,
            );
            let _ = ResetEvent(event);
        }
    }

    // Woken by input, by a message, or by the timeout. Either way the channel is only ever
    // polled, never blocked on, so the queue is never left unpumped while a drag is going.
    if let Some(message) = next_preview_message(rx) {
        return Some(message);
    }

    // Input alone is a reason to go round the loop now rather than to sit out the rest of
    // the tick: the queue holds the move the wait woke for.
    let mut msg = MSG::default();
    unsafe {
        if PeekMessageW(&mut msg, None, 0, 0, PM_NOREMOVE).as_bool() {
            return None;
        }
    }

    None
}

/// Wheel notches handed to a text preview. Signed: up is positive. Swapped to
/// zero by the preview thread, so a notch is counted once.
pub(crate) static TEXT_SCROLL_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.text_scroll_delta);

/// Wheel notches handed to a pinned picture, in the same units and on the same terms as
/// the text preview's own count above: signed, swapped to zero by the reader, and added
/// to only where the pointer is inside the box the pin published.
pub(crate) static PIN_ZOOM_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_zoom_delta);

/// Wheel notches handed to a pin's volume control, on the same terms as the counts
/// above: signed (up is louder), swapped to zero by the reader, and added to only
/// where the pointer is over the volume popup or the button that opens it.
pub(crate) static PIN_VOLUME_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_volume_delta);

/// Wheel notches handed to a pin's pace control, on the same terms as the volume count
/// above: signed (up is faster), swapped to zero by the reader, and added to only where
/// the pointer is over the pace's panel or the button that opens it.
pub(crate) static PIN_FPS_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_fps_delta);

/// Wheel notches handed to a pinned page's own text size, on the same terms again: a notch turned
/// over a page with `Ctrl` held is how large that page is drawn rather than where it is (see
/// `text_size_after_notches`).
pub(crate) static PIN_TEXT_SIZE_DELTA: Fact<AtomicI32> =
    Fact::of(|facts| &facts.pin_text_size_delta);

/// Wheel notches handed to the playlist band under a pinned sound's card, on the same terms: signed
/// (up is toward the first row), swapped to zero by the reader.
pub(crate) static PIN_PLAYLIST_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_playlist_delta);

/// Whether the preview on screen is the surface the pointer is standing on, published by the
/// preview thread once a tick.
///
/// It is what makes a pin *scrollable the moment it is raised*: a notch over a preview used to be
/// this app's only while the pin was the window the keyboard was in — Always On Top, or the window
/// the user had clicked into — so a pin raised over the listing they were working in took no notch
/// and had to be clicked once before it would scroll. The pointer is over the pin the whole time;
/// the keyboard is in the listing behind it, which is the point of the raise (see
/// `Pin Mode → Update Preview → Move to Top`).
///
/// It is published rather than asked here because a `WH_MOUSE_LL` callback may not walk the
/// desktop to find out what is in front — the same reason the pin's key owners are published by
/// the same tick (see `key_input::publish_pin_key_owner`). One tick of staleness is all it can be
/// wrong by, and a notch is turned by a hand that is not moving.
pub(crate) static PREVIEW_UNDER_POINTER: Fact<AtomicU32> =
    Fact::of(|facts| &facts.preview_under_pointer);

/// Publish what the pointer is on, from the tick that is allowed to ask the desktop (see
/// `PREVIEW_UNDER_POINTER`).
pub(crate) fn publish_preview_under_the_pointer(under: bool) {
    PREVIEW_UNDER_POINTER.store(u32::from(under), Ordering::Release);
}

/// Wheel notches a text preview has been given since this was last called, in
/// wheel units (120 to a notch).
pub(crate) fn take_text_scroll_delta() -> i32 {
    TEXT_SCROLL_DELTA.swap(0, Ordering::AcqRel)
}

/// Wheel notches a pinned page has been given for its own text size since this was last called, in
/// wheel units (120 to a notch). Signed, up being larger.
pub(crate) fn take_text_size_delta() -> i32 {
    PIN_TEXT_SIZE_DELTA.swap(0, Ordering::AcqRel)
}

/// Wheel notches a pinned picture has been given since this was last called, in wheel
/// units (120 to a notch). Signed, up being positive — which is a zoom in.
pub(crate) fn take_pin_zoom_delta() -> i32 {
    PIN_ZOOM_DELTA.swap(0, Ordering::AcqRel)
}

/// Wheel notches a pin's playlist band has been given since this was last called, in wheel units
/// (120 to a notch). Signed, up being toward the band's first row.
pub(crate) fn take_pin_playlist_delta() -> i32 {
    PIN_PLAYLIST_DELTA.swap(0, Ordering::AcqRel)
}

/// How many presses the desktop has handed to a window that is not ours since the run began.
///
/// **A pin takes no activation, so a click on another window is not something a pin is sent.** The low
/// level mouse hook is the one place this app sees one, and it counts it here: what a pin's search field
/// asks is whether the count has moved since it last looked, because a hand that has pressed something
/// else has named something else and the caret it was holding is ended by that (see
/// `pin_playlist::the_tick_is_owed_a_repaint`, and `note_a_press_elsewhere` below).
static PRESSES_ELSEWHERE: AtomicU64 = AtomicU64::new(0);

/// Note a press the desktop handed to a window that is not ours (see `PRESSES_ELSEWHERE`).
///
/// The hook is on every press on the desktop, so this is one atomic and nothing else.
pub(crate) fn note_a_press_elsewhere() {
    PRESSES_ELSEWHERE.fetch_add(1, Ordering::AcqRel);
}

/// How many presses elsewhere have been counted so far (see `PRESSES_ELSEWHERE`).
pub(crate) fn presses_elsewhere() -> u64 {
    PRESSES_ELSEWHERE.load(Ordering::Acquire)
}

/// Wheel notches a pin's volume control has been given since this was last called, in
/// wheel units (120 to a notch). Signed, up being louder.
pub(crate) fn take_pin_volume_delta() -> i32 {
    PIN_VOLUME_DELTA.swap(0, Ordering::AcqRel)
}

/// Wheel notches a pin's pace control has been given since this was last called, in wheel units
/// (120 to a notch). Signed, up being faster.
pub(crate) fn take_pin_fps_delta() -> i32 {
    PIN_FPS_DELTA.swap(0, Ordering::AcqRel)
}

/// Whether a pace notch is waiting to be read, so the preview loop can keep its frame cadence for
/// the glide it began (see `pin_volume_delta_pending`).
pub(crate) fn pin_fps_delta_pending() -> bool {
    PIN_FPS_DELTA.load(Ordering::Acquire) != 0
}

/// Whether a volume notch is waiting to be read, so the preview loop can keep its frame cadence
/// for it rather than let the level land on its own slow wait (see `wait_before_the_next_tick`).
pub(crate) fn pin_volume_delta_pending() -> bool {
    PIN_VOLUME_DELTA.load(Ordering::Acquire) != 0
}

/// The two window handles a standing pin answers keys for, as raw pointers, or zero.
///
/// Published by the preview loop on every tick rather than asked for from inside the hook, which
/// may not take a lock and may not walk the desktop: two atomics and a compare are all a
/// `WH_KEYBOARD_LL` callback may afford, because every keystroke on the machine waits for it to
/// return and Windows removes a hook that is slow.
pub(crate) static PIN_KEYS_OWNER: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_keys_owner);
pub(crate) static PIN_KEYS_VIDEO: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_keys_video);

/// Whether the standing pin is `Pin Mode → Always on Top`, published beside the two handles for
/// the same reason: a window that is above everything is the window the pointer is over, so the
/// notch a hand turns on it is the pin's whether or not the keyboard happens to be in it (see
/// `pin_owns_foreground`).
pub(crate) static PIN_KEYS_TOPMOST: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_keys_topmost);

/// Tell the hook which windows a standing pin is answering for, or that there is no such pin.
///
/// Called by the preview loop on the tick it settles the pin's chrome, which is the same tick that
/// already knows whether a pin is up and which player it is showing. Passing zero for the video
/// handle is the normal case — a pin showing an image has no player to lose keys to.
pub(crate) fn publish_pin_key_owner(owner: u64, video: u64) {
    PIN_KEYS_OWNER.store(owner, Ordering::Release);
    PIN_KEYS_VIDEO.store(video, Ordering::Release);
}

/// The two windows the pin of `block` answers keys for, as it last published them, or two zeros where
/// that viewer has no pin up (see `PIN_KEYS_OWNER`).
///
/// **A key of the pin's belongs to whichever window of the run holds it**, so the hook that takes one
/// asks every block before it decides the caret is nobody's (see `asked_blocks`).
pub(crate) fn the_windows_of_the_pin(block: &'static ViewerFacts) -> (u64, u64) {
    (
        PIN_KEYS_OWNER.in_block(block).load(Ordering::Acquire),
        PIN_KEYS_VIDEO.in_block(block).load(Ordering::Acquire),
    )
}

/// Whether that pin stands above every other window (see `PIN_KEYS_TOPMOST`).
pub(crate) fn the_pin_stands_over_everything(block: &'static ViewerFacts) -> bool {
    PIN_KEYS_TOPMOST.in_block(block).load(Ordering::Acquire)
}

/// The block whose pin answers for the window `foreground`, or `None` where no pin of this run's does.
///
/// **A key of the pin's belongs to whichever window of the run holds it**, and there is exactly one such
/// answer: the block is asked of every one the run has standing, and the key is counted in the one it
/// answers with (see `key_input::pin_owns_caret` for what a window of a pin's is).
pub(crate) fn the_pin_of_the_window(foreground: u64) -> Option<&'static ViewerFacts> {
    if foreground == 0 {
        return None;
    }

    asked_blocks().iter().flatten().copied().find(|block| {
        let (owner, video) = the_windows_of_the_pin(block);
        owner != 0 && (foreground == owner || (video != 0 && foreground == video))
    })
}

/// Whether a find bar is up over that pin's page (see `PIN_FIND_BAR_UP`).
pub(crate) fn the_find_bar_is_up(block: &'static ViewerFacts) -> bool {
    PIN_FIND_BAR_UP.in_block(block).load(Ordering::Acquire)
}

/// Whether the pointer stands on the surface that `block`'s viewer drew (see `PREVIEW_UNDER_POINTER`).
///
/// **It is one block's answer and not the run's**, which is the whole of what a detached window owes:
/// the window the pointer is standing on is the window whose published answer says so, and the viewer
/// that took the ring over is a viewer the pointer may be nowhere near.
pub(crate) fn the_pointer_is_on(block: &'static ViewerFacts) -> bool {
    PREVIEW_UNDER_POINTER
        .in_block(block)
        .load(Ordering::Acquire)
        != 0
}

/// Tell the hooks whether the standing pin is above every other window.
///
/// It is published rather than asked for where it is read for the reason the two handles above
/// are: a low-level callback may not take the configuration's lock, and every notch on the
/// machine waits for the answer. No pin up is the same answer as a pin that is not on top —
/// a hover preview stands in front of everything and needs no exemption (see
/// `pin_owns_foreground`).
pub(crate) fn publish_pin_always_on_top(always_on_top: bool) {
    PIN_KEYS_TOPMOST.store(always_on_top, Ordering::Release);
}

/// Whether the standing pin is shown the file the listing picks (`Pin Mode → Update Preview`),
/// published beside the two handles above for the same reason: the press road asks it from inside a
/// `WH_MOUSE_LL` callback, which may take no lock, and every press on the machine waits for the answer.
///
/// **It is what tells a press the pin owes its place from one the pick road is going to answer.** A
/// press in the listing behind a pin that follows that listing names the file the pin is about to be
/// shown, and the answer to it is the raise the pick makes — so the press must not put the pin behind
/// the listing first, which is the Explorer window flashing over the pin for the tick or ten the pick
/// takes to resolve and the pin takes to come back (see `a_press_puts_us_behind`). A pin that follows
/// nothing is a pin a press in the listing *is* the answer for, and it goes behind as it always has
/// (see `note_a_press`).
///
/// No pin up is the same answer as a pin that follows nothing: a hover is no window to be kept over a
/// listing it does not follow.
pub(crate) static PIN_FOLLOWS_THE_LISTING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_follows_the_listing);

/// Tell the press road whether the standing pin is shown the file the listing picks (see
/// `PIN_FOLLOWS_THE_LISTING`).
pub(crate) fn publish_the_pin_follows_the_listing(follows: bool) {
    PIN_FOLLOWS_THE_LISTING.store(follows, Ordering::Release);
}

/// Whether the standing pin is shown the file the listing picks, as the preview loop last published
/// it (see `PIN_FOLLOWS_THE_LISTING`).
pub(crate) fn the_pin_follows_the_listing() -> bool {
    PIN_FOLLOWS_THE_LISTING.load(Ordering::Acquire)
}

/// Whether the supported listing in front has an item of its file view focused — a row the mouse
/// selected or the keyboard walked — rather than its navigation pane, address bar, search box,
/// toolbar, title bar, a press on another program, or a view holding no item at all.
///
/// Published by the explorer hook each pinned tick for `Pin Mode → Shortcuts → In-Focus Only`: a
/// pin following the focused item of a supported listing in front counts as in focus there, and no
/// press or focus in the listing's chrome does (see `shortcut_reaches_the_pin`).
pub(crate) static PIN_LISTING_ITEM_FOCUSED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_listing_item_focused);

/// Tell the pin's shortcut reach whether the listing in front has an item of its file view focused
/// (see `PIN_LISTING_ITEM_FOCUSED`).
pub(crate) fn publish_pin_listing_item_focused(focused: bool) {
    PIN_LISTING_ITEM_FOCUSED.store(focused, Ordering::Release);
}

/// Whether the listing in front has an item of its file view focused, as the hook last published
/// it (see `PIN_LISTING_ITEM_FOCUSED`).
pub(crate) fn the_pin_listing_item_focused() -> bool {
    PIN_LISTING_ITEM_FOCUSED.load(Ordering::Acquire)
}

/// The pin's own key commands, one count per command of `PIN_COMMAND_COUNT`, in the order that table
/// lists them (see `take_pin_key_presses`).
static PIN_KEY_PRESSES: Fact<[AtomicU32; PIN_COMMAND_COUNT]> =
    Fact::of(|facts| &facts.pin_key_presses);

/// The Win chords a standing pin answers, in the order the numbers the hook counts them under name them:
/// the pin's own minimize, and its window carried to the display on that side (see
/// `key_input::pin_win_chord` and `preview_window::hook_pin_win_chord`).
static PIN_WIN_CHORDS: Fact<[AtomicU32; PIN_WIN_CHORD_COUNT]> =
    Fact::of(|facts| &facts.pin_win_chords);

/// Take this pin's Win chords, one number per chord and per press since the last call, in order.
///
/// The mirror of `take_pin_key_presses` for the chords that are the Shell's rather than the pin's, drained
/// on the same tick: a chord travels the path a press of the pin's own caption button does, and the loop
/// acts on it (see `ask_pin`).
pub(crate) fn take_pin_win_chords() -> Vec<u8> {
    PIN_WIN_CHORDS
        .iter()
        .enumerate()
        .flat_map(|(chord, count)| {
            std::iter::repeat_n(chord as u8, count.swap(0, Ordering::AcqRel) as usize)
        })
        .collect()
}

/// Count one Win chord the hook took for `block`'s pin, which the loop drains (see `take_pin_win_chords`).
///
/// Counted in the block whose window held the caret and in no other, for the reason a key command is (see
/// `note_a_pin_key_command`): the chord is about the pin of that window, and a viewer whose pin never held
/// the caret has nothing to carry.
pub(crate) fn note_a_pin_win_chord(block: &'static ViewerFacts, chord: u8) {
    if let Some(count) = PIN_WIN_CHORDS.in_block(block).get(chord as usize) {
        count.fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// Take the pin's own key commands, one count per command and per press since the last call.
pub(crate) fn take_pin_key_presses() -> Vec<u8> {
    PIN_KEY_PRESSES
        .iter()
        .enumerate()
        .flat_map(|(command, count)| {
            std::iter::repeat_n(command as u8, count.swap(0, Ordering::AcqRel) as usize)
        })
        .collect()
}

/// Count one press of a command of the pin's key, which the loop drains (see `take_pin_key_presses`).
///
/// The count is an atomic added to on a low-level hook's own thread, where nothing may be allocated and
/// nothing may wait, and it is per command because the order the presses came in is what the loop acts
/// on while the presses themselves are not messages.
///
/// It is counted in the block of the window whose caret took the key, and in no other: a command is
/// swallowed for one window, and a viewer whose pin never held the caret has nothing to act on.
pub(crate) fn note_a_pin_key_command(block: &'static ViewerFacts, command: u8) {
    if let Some(count) = PIN_KEY_PRESSES.in_block(block).get(command as usize) {
        count.fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// How many commands this hook has counted since the process started, which is the one thing a
/// reader of the two roads a pin's key can travel can tell apart: a key this hook counted never
/// became a message, and a key the pin's own window answered never came here (see `pin_owns_caret`).
///
/// It is a `static` of this module's rather than a field of `SeamFacts` because a test is the only
/// thing that reads it, and a section's layout is no place for a field only a test build has.
#[cfg(test)]
pub(crate) static PIN_KEY_COUNTED: AtomicU64 = AtomicU64::new(0);

/// The number of commands this hook has counted (see `PIN_KEY_COUNTED`).
#[cfg(test)]
pub(crate) fn pin_key_counted() -> u64 {
    PIN_KEY_COUNTED.load(Ordering::Relaxed)
}

/// Whether the playlist band's search field holds the pin's caret, published beside `PIN_FIND_BAR_UP`
/// and for the same reason: the field is the playlist's, the playlist has a lock, and a
/// `WH_KEYBOARD_LL` callback may take none. It changes what the hook may do for the same reason too —
/// a key it swallowed never becomes the `WM_CHAR` a query is typed from.
pub(crate) static PIN_PLAYLIST_SEARCH_UP: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_playlist_search_up);

/// Whether the playlist band's search field is the one the keys are going to (see
/// `PIN_PLAYLIST_SEARCH_UP`).
pub(crate) fn the_playlist_search_is_up(block: &'static ViewerFacts) -> bool {
    PIN_PLAYLIST_SEARCH_UP
        .in_block(block)
        .load(Ordering::Acquire)
}

/// Tell the hook whether the band's search field holds the caret.
pub(crate) fn publish_playlist_search_up(focused: bool) {
    PIN_PLAYLIST_SEARCH_UP.store(focused, Ordering::Release);
}

/// Whether a find bar is up over the standing pin's page, published beside the two handles and for
/// the same reason: `text_find::is_open` takes the media lock, and a `WH_KEYBOARD_LL` callback may
/// take none. It is also the one question that changes what this hook may do at all — a bar that is
/// up takes every key the pin would have answered, by passing it on.
pub(crate) static PIN_FIND_BAR_UP: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_find_bar_up);

/// Tell the hook whether a find bar is up over the pin's page.
///
/// **A swallowed key never becomes a character.** `TranslateMessage` runs after every low-level hook
/// has returned, so the `WM_CHAR` a text field types from exists only for a key-down the hook let
/// through. That is why a bar is not another reader of this hook's commands: while it is up the
/// pin's keys are the field's, and the field's road is a message (see `text_find::key_edit_with`).
pub(crate) fn publish_find_bar_up(open: bool) {
    PIN_FIND_BAR_UP.store(open, Ordering::Release);
}

/// Which of this app's own surfaces the pointer is on, published by the preview loop once a tick.
///
/// **It is published rather than asked because the surface is not the hook's to find.** One of the
/// three is a layered window drawn by the process on the other side of the seam, and the others are a
/// player's window and the engine's, which that process owns as well: `WindowFromPoint` in the tray
/// would name a handle the tray can hold but not draw a preview in, and the four questions the hook
/// asks of it — is the pointer on a preview at all, is it on a picture, on a page, on a film — are all
/// questions about what is *shown* rather than about what the desktop holds. One tick of staleness is
/// what a surface that appears under a hand can be wrong by, and the hand that put it there is not
/// also moving the wheel (see `PIN_KEYS_OWNER` for the same road and the same reason).
static PREVIEW_HOVER: Fact<AtomicU32> = Fact::of(|facts| &facts.preview_hover);

/// Whether the surface the pointer stands on is a picture, a film, or a page the engine draws — the
/// three of them, as the preview loop last saw the pointer (see `PREVIEW_HOVER`).
pub(crate) fn cursor_preview_hover() -> PreviewCursorHover {
    let published = PREVIEW_HOVER.load(Ordering::Acquire);

    PreviewCursorHover {
        image: published & 1 != 0,
        video: published & 2 != 0,
        engine: published & 4 != 0,
        custom: published & 8 != 0,
        custom_active: published & 16 != 0,
        custom_settling: published & 32 != 0,
    }
}

/// Publish which surface the pointer is on, from the tick that is allowed to ask the desktop (see
/// `PREVIEW_HOVER`).
pub(crate) fn publish_preview_cursor_hover(hover: PreviewCursorHover) {
    let published = u32::from(hover.image)
        | (u32::from(hover.video) << 1)
        | (u32::from(hover.engine) << 2)
        | (u32::from(hover.custom) << 3)
        | (u32::from(hover.custom_active) << 4)
        | (u32::from(hover.custom_settling) << 5);

    PREVIEW_HOVER.store(published, Ordering::Release);
}

/// The box the preview surface on screen stands in, published by the preview loop once a tick: what the
/// hook asks instead of walking the desktop for a window it does not own (see `preview_screen_rect`).
pub(crate) static PREVIEW_SCREEN_RECT: PublishedRegion =
    PublishedRegion::of(|facts| &facts.preview_rect);

/// The box the preview surface on screen stands in, or nothing where none is (see
/// `PREVIEW_SCREEN_RECT`).
///
/// It is the engine's own box where a document is what is shown, because that is where a document is
/// drawn: a page that runs is held through the rectangle the engine put its window in, and the hook
/// cannot ask the engine for it (see `preview_pointer_hold`).
pub(crate) fn preview_screen_rect() -> Option<(i32, i32, i32, i32)> {
    PREVIEW_SCREEN_RECT.get()
}

/// Whether the page the engine is drawing is one that **runs** — a document with script of its own in
/// it rather than a picture of one — published beside the box above.
///
/// It is published rather than derived because the two things it is made of are the preview side's: the
/// path the engine is showing, and whether that path is a page at all (see `html_is_engine_drawn`).
/// The rule the hook reads it by is the one the preview side reads for itself: a page that runs is held
/// through its own rectangle, and a document that cannot be touched is dismissed by the pointer as a
/// picture is (see `preview_pointer_hold`).
pub(crate) static ENGINE_PAGE_RUNS: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_page_runs);

/// Whether a drag that began on the page the engine drew is still down.
///
/// The hook keeps it — a press inside the engine's rectangle arms it, and a tick with no button down at
/// all stands it down, which is the only reading that says the drag is over — and the preview side
/// reads it, which is why it crosses. A drag cannot be seen from where the pointer has got to: the page
/// is under the hand only where the drag began, and everything after that is the page being orbited or
/// panned (see `preview_pointer_hold`).
pub(crate) static ENGINE_PAGE_DRAG: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_page_drag);

/// Whether the page the engine is drawing is one that runs (see `ENGINE_PAGE_RUNS`), as the viewer
/// serving the hovers published it: a detached window's page is a pin the user is working in and not a
/// preview the hook's press rule is about.
pub(crate) fn the_engine_page_runs() -> bool {
    ENGINE_PAGE_RUNS.load(Ordering::Acquire)
}

/// The window the engine draws a document in, while it has one: written where the engine's own handle
/// moves, and back to `0` where the window is destroyed.
///
/// **It crosses because the keyboard is the tray's to answer for.** A click into a page that runs makes
/// the engine's window the foreground, and the app's key hook stands down for it — but the window is the
/// viewer process's, so a handle kept beside the engine answers `0` on the side that asks (see
/// `window_state::engine_owns_the_keyboard`). The handle rather than the hook's own verdict is what is
/// published because that verdict is made of the foreground and of the window's children, which only
/// the side that can ask Win32 for them can make (see `window_state::is_our_own_window`).
///
/// No staleness is accepted here, and none is needed: the writer is the one place the handle changes,
/// where the window is made and where it is destroyed.
pub(crate) static ENGINE_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.engine_hwnd);

/// Whether the engine is showing a document at all, published where the engine's own answer moves.
///
/// It is the tray's question and the viewer's fact: the stalled-preview sweep ends the engines a loop
/// that stopped ticking left behind, and a browser drawing a document is the preview itself while it is
/// up rather than an engine being kept (see `probe_trace::end_engines_of_a_stalled_preview`). One bool
/// rather than the shown page's path, because the sweep asks only whether a page is on screen — a name
/// would be a buffer and a torn read for an identity nothing on this side asks for.
pub(crate) static ENGINE_SHOWING: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_showing);

/// Whether a text preview in full mode is on screen, which is the one thing a pointer can rest on to
/// select from and scroll.
///
/// The hold the hook leaves the pointer in is answered from the two boxes below, and both are the
/// preview side's to publish: the window they are measured from is not the hook's, and a pointer the
/// hook dismissed is a preview the hook's own `hide_preview` takes down before its tick asks again.
pub(crate) static TEXT_PREVIEW_HOLDING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.text_preview_holding);

/// Whether what is on screen is the spinner a page is being rendered behind.
///
/// It holds the pointer through the item the wait is for rather than through a box of its own: the
/// spinner is placed at the hand and follows it, so a box of its own would be one the pointer could
/// never leave (see `preview_pointer_hold` and `POINTER_ITEM_BOX`).
pub(crate) static WAITING_PREVIEW_HOLDING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.waiting_preview_holding);

/// The two boxes a preview holds the pointer through, published whole: the journey from the point a
/// hover was opened from to the preview, and the preview itself.
///
/// **They are packed words and not a list**, because the reader is the hook's own tick and the writer
/// is a preview loop on the other side of the seam: a list is a length, a pointer and a heap the other
/// process does not share. Two boxes is all any caller publishes — a text preview's journey and its
/// box, or a pinned window's own box alone — so a slot per box is the whole of it, and a rectangle is
/// packed into each slot whole, which is what makes a torn box impossible to read.
pub(crate) static HOLD_REGION_JOURNEY: PublishedRegion =
    PublishedRegion::of(|facts| &facts.hold_region_journey);
pub(crate) static HOLD_REGION_PREVIEW: PublishedRegion =
    PublishedRegion::of(|facts| &facts.hold_region_preview);

/// The box the view drew the item under the pointer in: the hook's own answer about where the pointer
/// is, published with every look at that item and withdrawn with the window.
///
/// It is what holds a reveal to the item a hover was resolved from, what tells the hook a pointer that
/// has crossed to another row has moved at all, and what a spinner holds the pointer through. Both
/// sides read it and both sides write it — the item is found on the hook's thread and a window going
/// down withdraws it on the preview side — which is why it is one packed word here rather than the
/// locked `Option` it was while both sides were one process: a hook callback may take no lock, and a
/// box read half from one publish and half from the next names a place no item is drawn in.
pub(crate) static POINTER_ITEM_BOX: PublishedRegion =
    PublishedRegion::of(|facts| &facts.pointer_item_box);

/// The left mouse button's state and how many presses it has taken, as the one place in this app that
/// reads the buttons published it (see `pin_drag::left_button_down`).
///
/// `GetAsyncKeyState`'s low-order bit says a key has been pressed since the previous call and is spent
/// by any call for that key, whichever thread makes it: the hook and the pin's own press handling poll
/// at different rates, so a click was answered by whichever of them read it first. The count is a
/// count rather than a bit for the opposite reason — the preview side polls slower, and a bit
/// published and published again reads as no press at all.
pub(crate) static PIN_MEDIA_LEFT_DOWN: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_media_left_down);
pub(crate) static PIN_MEDIA_LEFT_PRESSES: Fact<AtomicU64> =
    Fact::of(|facts| &facts.pin_media_left_presses);

/// The boxes a standing pin's own buttons answer a press in, in screen coordinates, published whole.
///
/// The hook reads a press on this app's own window as a press on the listing the window stands over, so
/// a press on a caption's Minimize or on a sound card's own controls would arrive with the file drawn
/// under it (see `pin_button_covers`). **The boxes rather than a mask of which buttons the pin has**:
/// the question asked is about a point, and the only other road is to publish the pin's whole chrome
/// geometry — its content box, band rows, display scale and display options — so that the tray can lay
/// the buttons out again, which is more facts to cross *and* an answer that can disagree with the one
/// the window procedure gives the same press. The geometry is published instead of the verdict, so the
/// intersection is a comparison the hook can afford inside its own callback.
pub(crate) fn publish_pin_buttons(boxes: [Option<(i32, i32, i32, i32)>; PIN_BUTTONS]) {
    let published = the_serving_facts().pin_buttons.as_slice();
    for (cell, region) in published.iter().zip(boxes) {
        cell.store(pack_a_box(region), Ordering::Release);
    }
}

/// Whether a screen point is on one of a standing pin's own buttons (see `publish_pin_buttons`).
///
/// Half-open on every edge, which is how a window hit-test reads a rectangle and how the button's own
/// press is read: a point on a box's right or bottom edge is outside it.
///
/// **The block whose pin is up is asked and no other**: buttons published by a block with no pin up
/// — a viewer that left the ring with its detached window, or one that has already ended its pin —
/// are no standing pin's buttons. A window of its own publishes no pin of the tray's at all, and a
/// press on it is read off its box (`preview_window_rect`).
pub(crate) fn pin_button_covers(point: (i32, i32)) -> bool {
    let (x, y) = point;
    let Some(block) = the_pin_block() else {
        return false;
    };

    block.pin_buttons.iter().any(|cell| {
        unpack_a_box(cell.load(Ordering::Acquire)).is_some_and(|(left, top, right, bottom)| {
            x >= left && x < right && y >= top && y < bottom
        })
    })
}

/// The monotonic tick count of the preview loop's last tick, in milliseconds since the machine
/// started: a clock both processes can read and no wall-clock step moves (see `preview_stall_ms`).
static PREVIEW_ALIVE_TICK_MS: Fact<AtomicU64> = Fact::of(|facts| &facts.preview_alive_tick_ms);

/// How long the preview loop has been quiet, in milliseconds: the age of its last tick, growing for as
/// long as the loop is inside work that has not come back.
///
/// **A monotonic clock, because the two ends are two processes and the wall clock can move.** An
/// `Instant` is this process's own and cannot be read in another, so what crosses is
/// `GetTickCount64`'s milliseconds since the machine started, and the age is the difference between
/// that number and the one the reader's own call gives. A loop that has never ticked answers with no
/// quiet at all: a preview that has not been begun is not a preview that has stopped. Nothing here
/// waits on the loop or looks for it — it is only ever a number read.
///
/// It is the block of the viewer the hovers are served from, and no other's: a detached window whose
/// loop has stopped is a pin of the user's standing still, not a preview the sweep owes an answer for.
pub(crate) fn preview_stall_ms() -> u64 {
    let alive = PREVIEW_ALIVE_TICK_MS.load(Ordering::Relaxed);
    if alive == 0 {
        return 0;
    }

    let now = tick_millis();
    now.saturating_sub(alive)
}

/// Note that the preview loop has run a tick, whether the tick did anything or not: a loop waiting on
/// the channel for a hover is a loop that is working (see `preview_stall_ms`).
pub(crate) fn note_the_preview_ticked() {
    PREVIEW_ALIVE_TICK_MS.store(tick_millis(), Ordering::Relaxed);
}

/// Milliseconds since the machine started, from the one clock two processes can both read without a
/// wall-clock step moving it under them (see `app::afk` and `preview_stall_ms`).
pub(crate) fn tick_millis() -> u64 {
    // Safety: asks the kernel for a counter; nothing is dereferenced.
    unsafe { GetTickCount64() }
}

/// Milliseconds since the epoch, for genuine wall-clock callers.
#[allow(dead_code)]
pub(crate) fn unix_millis() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|age| age.as_millis() as u64)
        .unwrap_or_default()
}

/// What the preview side tells the tray side, on a channel of its own.
///
/// Three things, and all three are notices rather than questions: a setting the pin's own chrome can
/// be asked to turn, a shortcut pressed at a preview, and a line for the hook's click trace. None of
/// them is answered, which is why they travel one way and why the sender never waits for one to be
/// read — a preview thread that blocked on the tray would be a picture that stopped while a menu was
/// open.
pub(crate) enum TrayMessage {
    /// The pin's **Always On Top** was turned over from the pin itself — its caption button, or the
    /// key bound to the same command. The setting is a row of the tray's with a file behind it, so the
    /// flip is asked for here and made there; the pin is told again by the message the flip sends
    /// (see `PreviewMessage::PinChanged`), which is the whole of what makes the answer arrive once the
    /// file says what it says rather than once the ask was made.
    TogglePinAlwaysOnTop,
    /// The preview shortcut was pressed over Explorer, and previews are switched off or on. It is
    /// counted by the low-level keyboard hook and was acted on by the preview loop only because that
    /// loop is where it happened to be drained; the switch is the tray's own, and the loop's business
    /// is not to hold a setting.
    TogglePreviewEnabled,
    /// One line for the hook's click trace, already built and not yet written (see
    /// `note_a_pin_click`). It is a `String` because the side that writes it also decides the file, the
    /// gate and the words around it, and because a line built on the asking side is a line built
    /// whether or not the run asked for any.
    PinClick(String),
    /// A viewer's pin has become a window of its own, and there is nobody drawing the hovers until this
    /// run has a viewer again (see `app::detach`). It carries the pid of the window that left, which is
    /// the one this run keeps beside the viewer that serves the hovers from then on: that process is
    /// still standing on the screen, and it is standing there as nobody's pin.
    ViewerDetached(u32),
}

/// One message as the bytes a ring carries: which message it is, the text it names, and the numbers its
/// variant carries.
///
/// It has a fixed shape because a slot in a shared section does: nothing in it is a pointer, so a message
/// the tray writes reads the same in the viewer, and nothing in it is allocated, so a message is written
/// on a hook's own thread without a lock and without a heap. A variant whose payload is not a fixed
/// number of bytes is not carried at all (see `of_preview`).
///
/// **The text is the path a message names, or the line a notice carries**, and it is one field for the
/// reason a slot is one shape: a line of a click trace is not a path and is short, and a second buffer
/// would be a second length to keep in step with the first.
#[repr(C)]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct SeamMessage {
    /// Which variant this is, as one of the `TAG_*` constants below.
    tag: u8,
    /// `text_len` units of UTF-16: the path a variant names, or the line a notice carries.
    text: [u16; SEAM_TEXT_UNITS],
    text_len: u32,
    /// What the variant carries besides its text, in the order the variant writes its fields.
    numbers: [i64; SEAM_NUMBERS],
}

impl SeamMessage {
    /// No message: what a slot holds before anything is written in it.
    const EMPTY: Self = Self {
        tag: 0,
        text: [0; SEAM_TEXT_UNITS],
        text_len: 0,
        numbers: [0; SEAM_NUMBERS],
    };

    // What each variant is tagged with. A tag is a number rather than a `repr` enum's discriminant because a
    // tag read out of a section is a byte this build may not know, and a byte that is not a variant of a
    // fieldless enum is not a value to hand the compiler.
    const SHOW: u8 = 1;
    const SHOW_KEYBOARD: u8 = 2;
    const HIDE: u8 = 3;
    const REFRESH: u8 = 4;
    const REFRESH_TYPES: u8 = 5;
    const PIN: u8 = 6;
    const PIN_BOX: u8 = 7;
    const PIN_UPDATE: u8 = 8;
    const PIN_PRESS: u8 = 9;
    const PIN_NO_PICK: u8 = 10;
    const PIN_CHANGED: u8 = 11;
    const TRAY_VOLUME: u8 = 12;
    const TRAY_TEXT_SIZE: u8 = 13;
    const FORGET_VIDEO_GEOMETRY: u8 = 14;
    const KEEP_EXTRACTION: u8 = 15;
    const OFFICE_RENDER_READY: u8 = 16;
    const VIDEO_PROBED: u8 = 17;
    const MEASURE_PROBED: u8 = 18;
    const VIDEO_SUBTITLES_READY: u8 = 19;
    const MAGICK_READY: u8 = 20;
    const PEAZIP_READY: u8 = 21;
    const TOGGLE_PIN_ALWAYS_ON_TOP: u8 = 22;
    const TOGGLE_PREVIEW_ENABLED: u8 = 23;
    const PIN_CLICK: u8 = 24;
    const STOP_ENGINES: u8 = 25;
    const HIDE_HTML_PAGE: u8 = 26;
    const TRIM_CACHES: u8 = 27;
    const KILL_STRAY_PLAYER: u8 = 28;
    const VIEWER_DETACHED: u8 = 29;
    const PIN_WALK_AGAIN: u8 = 30;
    const PIN_RESTORE: u8 = 31;
    const PIN_COLD: u8 = 32;
    const CONFIG_CHANGED: u8 = 33;

    /// A message tagged `tag` carrying `numbers` in that order, and no text yet.
    fn of(tag: u8, numbers: &[i64]) -> Self {
        let mut carried = [0; SEAM_NUMBERS];
        // A variant wider than a slot would lose its last numbers here, which is what the round trip of
        // every variant is a test of.
        for (into, from) in carried.iter_mut().zip(numbers) {
            *into = *from;
        }

        Self {
            tag,
            numbers: carried,
            ..Self::EMPTY
        }
    }

    /// Fill in the text the message carries, or answer `None` where it does not fit a slot.
    ///
    /// shortcut: a path longer than `SEAM_TEXT_UNITS` units is a message lost rather than a path
    /// truncated into another file's; upgrade if a user ever meets a path that long.
    fn with_text(mut self, text: impl Iterator<Item = u16>) -> Option<Self> {
        for unit in text {
            let at = self.text_len as usize;
            if at == SEAM_TEXT_UNITS {
                return None;
            }

            self.text[at] = unit;
            self.text_len += 1;
        }

        Some(self)
    }

    /// The text as the path it names, or `None` where it names none.
    fn path(&self) -> Option<PathBuf> {
        if self.text_len == 0 {
            return None;
        }

        Some(PathBuf::from(OsString::from_wide(
            &self.text[..self.text_len as usize],
        )))
    }

    /// The text as the line a notice carries.
    fn line(&self) -> String {
        String::from_utf16_lossy(&self.text[..self.text_len as usize])
    }

    /// A preview message as the slot it travels in, or `None` for one that is not carried at all.
    ///
    /// **A planner's answer is the one that is not carried.** What it holds is a whole playlist and the
    /// name of a program, and neither is a fixed number of bytes; nothing of it crosses either, because
    /// the question is asked of the planner by the preview side and answered on it (see `PinPlanned`).
    fn of_preview(message: &PreviewMessage) -> Option<Self> {
        match message {
            PreviewMessage::Show(path, x, y, region) => {
                let column = a_flag(region.is_some_and(|region| region.column));
                let (left, top, right, bottom) = a_box(region.map(|region| region.region));
                Self::of(
                    Self::SHOW,
                    &[
                        *x as i64,
                        *y as i64,
                        a_flag(region.is_some()),
                        left,
                        top,
                        right,
                        bottom,
                        column,
                    ],
                )
                .with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::ShowKeyboard(path, x, y, width, height, region, row) => {
                let (left, top, right, bottom) = a_box(*region);
                Self::of(
                    Self::SHOW_KEYBOARD,
                    &[
                        *x as i64,
                        *y as i64,
                        *width as i64,
                        *height as i64,
                        a_flag(region.is_some()),
                        left,
                        top,
                        right,
                        bottom,
                        a_flag(*row),
                    ],
                )
                .with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::Hide => Some(Self::of(Self::HIDE, &[])),
            PreviewMessage::Refresh => Some(Self::of(Self::REFRESH, &[])),
            PreviewMessage::RefreshTypes => Some(Self::of(Self::REFRESH_TYPES, &[])),
            PreviewMessage::StopEngines => Some(Self::of(Self::STOP_ENGINES, &[])),
            PreviewMessage::HideHtmlPage => Some(Self::of(Self::HIDE_HTML_PAGE, &[])),
            PreviewMessage::TrimCaches => Some(Self::of(Self::TRIM_CACHES, &[])),
            PreviewMessage::KillStrayPlayer => Some(Self::of(Self::KILL_STRAY_PLAYER, &[])),
            PreviewMessage::Pin {
                path,
                rect,
                arriving,
            } => {
                let (left, top, right, bottom) = a_box(Some(*rect));
                Self::of(Self::PIN, &[left, top, right, bottom, a_flag(*arriving)])
                    .with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::PinBox(rect) => {
                let (left, top, right, bottom) = a_box(Some(*rect));
                Some(Self::of(Self::PIN_BOX, &[left, top, right, bottom]))
            }
            PreviewMessage::PinCold { path } => {
                Self::of(Self::PIN_COLD, &[]).with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::PinUpdate(path) => {
                Self::of(Self::PIN_UPDATE, &[]).with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::PinPress { window } => {
                Some(Self::of(Self::PIN_PRESS, &[*window as i64]))
            }
            PreviewMessage::PinNoPick { window } => {
                Some(Self::of(Self::PIN_NO_PICK, &[*window as i64]))
            }
            PreviewMessage::PinChanged => Some(Self::of(Self::PIN_CHANGED, &[])),
            PreviewMessage::TrayVolume { audio } => {
                Some(Self::of(Self::TRAY_VOLUME, &[a_flag(*audio)]))
            }
            PreviewMessage::TrayTextSize { percent } => {
                Some(Self::of(Self::TRAY_TEXT_SIZE, &[*percent as i64]))
            }
            PreviewMessage::ConfigChanged => Some(Self::of(Self::CONFIG_CHANGED, &[])),
            PreviewMessage::ForgetVideoGeometry => Some(Self::of(Self::FORGET_VIDEO_GEOMETRY, &[])),
            PreviewMessage::KeepExtraction { path } => {
                let numbers = [a_flag(path.is_some())];
                match path {
                    Some(path) => Self::of(Self::KEEP_EXTRACTION, &numbers)
                        .with_text(path.as_os_str().encode_wide()),
                    None => Some(Self::of(Self::KEEP_EXTRACTION, &numbers)),
                }
            }
            PreviewMessage::OfficeRenderReady {
                path,
                generation,
                ok,
            } => Self::of(
                Self::OFFICE_RENDER_READY,
                &[*generation as i64, a_flag(*ok)],
            )
            .with_text(path.as_os_str().encode_wide()),
            PreviewMessage::VideoProbed { path, generation } => {
                Self::of(Self::VIDEO_PROBED, &[*generation as i64])
                    .with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::MeasureProbed { path, size } => {
                let (width, height) =
                    size.map_or((0, 0), |(width, height)| (width as i64, height as i64));
                Self::of(
                    Self::MEASURE_PROBED,
                    &[a_flag(size.is_some()), width, height],
                )
                .with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::PinAnswered(_) => None,
            PreviewMessage::PinWalkAgain => Some(Self::of(Self::PIN_WALK_AGAIN, &[])),
            PreviewMessage::PinRestore => Some(Self::of(Self::PIN_RESTORE, &[])),
            PreviewMessage::VideoSubtitlesReady(path) => {
                Self::of(Self::VIDEO_SUBTITLES_READY, &[]).with_text(path.as_os_str().encode_wide())
            }
            PreviewMessage::MagickReady {
                path,
                generation,
                ok,
            } => Self::of(Self::MAGICK_READY, &[*generation as i64, a_flag(*ok)])
                .with_text(path.as_os_str().encode_wide()),
            PreviewMessage::PeazipReady {
                path,
                generation,
                ok,
            } => Self::of(Self::PEAZIP_READY, &[*generation as i64, a_flag(*ok)])
                .with_text(path.as_os_str().encode_wide()),
        }
    }

    /// A tray message as the slot it travels in.
    fn of_tray(message: &TrayMessage) -> Option<Self> {
        match message {
            TrayMessage::TogglePinAlwaysOnTop => {
                Some(Self::of(Self::TOGGLE_PIN_ALWAYS_ON_TOP, &[]))
            }
            TrayMessage::TogglePreviewEnabled => Some(Self::of(Self::TOGGLE_PREVIEW_ENABLED, &[])),
            TrayMessage::PinClick(line) => {
                Self::of(Self::PIN_CLICK, &[]).with_text(line.encode_utf16())
            }
            TrayMessage::ViewerDetached(pid) => {
                Some(Self::of(Self::VIEWER_DETACHED, &[i64::from(*pid)]))
            }
        }
    }

    /// The preview message this slot carries, or `None` where it carries none of them.
    ///
    /// The `_` arm is the tag of a message the other way, or a byte this build does not know. Losing that
    /// message is better than reading another one out of it: the tag is the only thing a slot says about
    /// itself, and a slot is not a thing to trust a variant out of.
    fn as_preview(self) -> Option<PreviewMessage> {
        let numbers = &self.numbers;
        Some(match self.tag {
            Self::SHOW => {
                let region = (numbers[2] != 0).then(|| {
                    let region = box_of(numbers, 3);
                    if numbers[7] != 0 {
                        AvoidRegion::column(region)
                    } else {
                        AvoidRegion::text(region)
                    }
                });
                PreviewMessage::Show(self.path()?, numbers[0] as i32, numbers[1] as i32, region)
            }
            Self::SHOW_KEYBOARD => PreviewMessage::ShowKeyboard(
                self.path()?,
                numbers[0] as i32,
                numbers[1] as i32,
                numbers[2] as i32,
                numbers[3] as i32,
                (numbers[4] != 0).then(|| box_of(numbers, 5)),
                numbers[9] != 0,
            ),
            Self::HIDE => PreviewMessage::Hide,
            Self::REFRESH => PreviewMessage::Refresh,
            Self::REFRESH_TYPES => PreviewMessage::RefreshTypes,
            Self::STOP_ENGINES => PreviewMessage::StopEngines,
            Self::HIDE_HTML_PAGE => PreviewMessage::HideHtmlPage,
            Self::TRIM_CACHES => PreviewMessage::TrimCaches,
            Self::KILL_STRAY_PLAYER => PreviewMessage::KillStrayPlayer,
            Self::PIN => PreviewMessage::Pin {
                path: self.path()?,
                rect: box_of(numbers, 0),
                arriving: numbers[4] != 0,
            },
            Self::PIN_BOX => PreviewMessage::PinBox(box_of(numbers, 0)),
            Self::PIN_COLD => PreviewMessage::PinCold { path: self.path()? },
            Self::PIN_UPDATE => PreviewMessage::PinUpdate(self.path()?),
            Self::PIN_PRESS => PreviewMessage::PinPress {
                window: numbers[0] as isize,
            },
            Self::PIN_NO_PICK => PreviewMessage::PinNoPick {
                window: numbers[0] as isize,
            },
            Self::PIN_CHANGED => PreviewMessage::PinChanged,
            Self::PIN_WALK_AGAIN => PreviewMessage::PinWalkAgain,
            Self::PIN_RESTORE => PreviewMessage::PinRestore,
            Self::TRAY_VOLUME => PreviewMessage::TrayVolume {
                audio: numbers[0] != 0,
            },
            Self::TRAY_TEXT_SIZE => PreviewMessage::TrayTextSize {
                percent: numbers[0] as u32,
            },
            Self::CONFIG_CHANGED => PreviewMessage::ConfigChanged,
            Self::FORGET_VIDEO_GEOMETRY => PreviewMessage::ForgetVideoGeometry,
            Self::KEEP_EXTRACTION => PreviewMessage::KeepExtraction {
                path: if numbers[0] == 0 {
                    None
                } else {
                    Some(self.path()?)
                },
            },
            Self::OFFICE_RENDER_READY => PreviewMessage::OfficeRenderReady {
                path: self.path()?,
                generation: numbers[0] as u64,
                ok: numbers[1] != 0,
            },
            Self::VIDEO_PROBED => PreviewMessage::VideoProbed {
                path: self.path()?,
                generation: numbers[0] as u64,
            },
            Self::MEASURE_PROBED => PreviewMessage::MeasureProbed {
                path: self.path()?,
                size: (numbers[0] != 0).then(|| (numbers[1] as u32, numbers[2] as u32)),
            },
            Self::VIDEO_SUBTITLES_READY => PreviewMessage::VideoSubtitlesReady(self.path()?),
            Self::MAGICK_READY => PreviewMessage::MagickReady {
                path: self.path()?,
                generation: numbers[0] as u64,
                ok: numbers[1] != 0,
            },
            Self::PEAZIP_READY => PreviewMessage::PeazipReady {
                path: self.path()?,
                generation: numbers[0] as u64,
                ok: numbers[1] != 0,
            },
            _ => return None,
        })
    }

    /// The tray message this slot carries, or `None` where it carries none of them (see `as_preview`).
    fn as_tray(self) -> Option<TrayMessage> {
        Some(match self.tag {
            Self::TOGGLE_PIN_ALWAYS_ON_TOP => TrayMessage::TogglePinAlwaysOnTop,
            Self::TOGGLE_PREVIEW_ENABLED => TrayMessage::TogglePreviewEnabled,
            Self::PIN_CLICK => TrayMessage::PinClick(self.line()),
            Self::VIEWER_DETACHED => TrayMessage::ViewerDetached(self.numbers[0] as u32),
            _ => return None,
        })
    }
}

/// One for a yes and zero for a no, which is how a slot carries a flag.
const fn a_flag(flag: bool) -> i64 {
    if flag {
        1
    } else {
        0
    }
}

/// A box as the four numbers a slot carries, or four zeros where there is none.
fn a_box(region: Option<ScreenRegion>) -> (i64, i64, i64, i64) {
    region.map_or((0, 0, 0, 0), |(left, top, right, bottom)| {
        (
            i64::from(left),
            i64::from(top),
            i64::from(right),
            i64::from(bottom),
        )
    })
}

/// The box four of a slot's numbers are, read from `at`.
fn box_of(numbers: &[i64], at: usize) -> ScreenRegion {
    let edge = |at: usize| numbers[at] as i32;
    (edge(at), edge(at + 1), edge(at + 2), edge(at + 3))
}

/// Say that a message did not fit the ring it was sent on, on the trace a run asks for when what is under
/// the seam is being measured.
///
/// The line is built only where a run asked for it, and it is written on whatever thread the sender was:
/// a loss is the exceptional case already, and a lost message reported is a session whose rings are too
/// small rather than one where a sender should have waited.
fn note_a_lost_message(direction: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_none() {
        return;
    }

    eprintln!("seam: the {direction} ring is full, message dropped");
}

/// Say that a name longer than a slot carries had no channel of this process to fall back to, on the trace
/// a run asks for when what is under the seam is being measured.
///
/// A slot carries `SEAM_TEXT_UNITS` units and a longer name is a message `SeamMessage::of_preview` refuses
/// (see `with_text`), which is the one way a message reaches the fall-through in `send_preview` without a
/// slot: a hover of a path past that bound is a preview the viewer never hears, and the process that can
/// only lose it this way is the tray, which has no loop of its own to hand it to.
fn note_a_name_a_slot_could_not_carry() {
    if std::env::var_os("RHP_SEAM_TRACE").is_none() {
        return;
    }

    eprintln!("seam: a name longer than a slot carries, and this process reads no channel: message dropped");
}

/// The channel the two, and the one event its sends are announced on.
///
/// Both ends are made here rather than handed in by whoever starts first: the tray side's reader is a
/// loop that begins with the hook and the preview thread's writer begins with the window, and neither
/// is a place to be told about the other's start-up. It is a queue rather than an atomic because a
/// trace line does not fit one and because the order the asks are made in is the order they must be
/// answered in; nothing here is on a hook's own callback, which is the only place a lock is forbidden.
struct TrayChannel {
    sender: Mutex<Sender<TrayMessage>>,
    receiver: Mutex<Receiver<TrayMessage>>,
}

static TRAY_CHANNEL: Lazy<TrayChannel> = Lazy::new(|| {
    let (sender, receiver) = std::sync::mpsc::channel();
    TrayChannel {
        sender: Mutex::new(sender),
        receiver: Mutex::new(receiver),
    }
});

/// The event a tray message's send is announced on, so a thread waiting for one sleeps on the channel
/// as well as on its own clock.
///
/// It is an event of its own rather than the preview channel's: the two waits are on different threads
/// — the preview loop waits for a hover, the hook for a pin — and an event one of them resets after
/// its wait would be an event the other could be woken by and find nothing on the channel it read.
pub(crate) fn tray_channel_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-tray");
        // Safety: an event with a name of this run's own and no security descriptor, manual-reset,
        // which is what a wait that may be woken several times before it is read wants.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Wake the hook where it stands, without a message: what a pin-key press counted on a hook's own
/// thread asks for (see `note_a_pin_press`), and what a config change the hook has not looked at
/// yet asks for too.
///
/// The wait this ends is the hook loop's own (see `wait_for_the_tray`): a press is answered on the
/// loop's next turn, and a loop sitting out its held-back sleep would otherwise answer it up to a
/// second late.
pub(crate) fn wake_tray() {
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(tray_channel_event());
    }
}

/// The event every configuration watcher waits on: signalled when a setting has been published
/// or the run is ending, so the watcher sleeps rather than polling.
///
/// Named for the run like the other seam events, so the tray's publication reaches every viewer's
/// watcher across the process boundary; manual-reset so a wake cannot be lost between two waiters.
pub(crate) fn config_changed_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-config");
        // Safety: an event with a name of this run's own and no security descriptor, manual-reset,
        // which is what a wait that may be woken by more than one process wants.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Wake every configuration watcher: a setting was published, or the run is ending.
pub(crate) fn wake_config_watcher() {
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(config_changed_event());
    }
    // **And every window of the run's own preview loop is woken for the change too.** The config
    // event is one manual-reset event for the whole run and each watcher resets it after its wait,
    // so a watcher that was not first to wake can miss it; the loop itself asks the generation on
    // every tick, so waking the loop is what makes a setting reach a detached window at once
    // rather than at the end of its idle wait.
    for block in asked_blocks().iter().flatten() {
        wake_the_viewer_of(block);
    }
}

/// Tell the tray side something, and wake it where it stands, answering whether the message was
/// carried — as `send_preview_here` answers for the other direction.
///
/// The send is signalled after the message is in the channel rather than before, so a wait that is
/// already armed can only be woken by something there is to read. A ring with no room still
/// signals either way — a reader woken by it drains what it has, which makes room for the next —
/// but the answer is `false` there (and where the channel's own send fails), so a caller holding
/// state behind the message, as the toggle drain holds a counted press, can keep that state until
/// a send is carried rather than lose it to a full ring.
pub(crate) fn send_tray(message: TrayMessage) -> bool {
    if the_rings_carry_messages() {
        // A notice the ring has no room for is dropped rather than waited on: a preview thread that
        // blocked on the tray would be a picture that stopped while a menu was open.
        let carried = SeamMessage::of_tray(&message)
            .is_some_and(|slot| the_run_facts().tray_ring.push(slot, "tray"));
        // Safety: an event of this run's own, signalled: nothing here is dereferenced.
        unsafe {
            let _ = SetEvent(tray_channel_event());
        }
        return carried;
    }

    let sender = TRAY_CHANNEL
        .sender
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let carried = sender.send(message).is_ok();
    if carried {
        unsafe {
            let _ = SetEvent(tray_channel_event());
        }
    }
    carried
}

/// Everything the preview side has told the tray side since this was last called, in order.
pub(crate) fn take_tray_messages() -> Vec<TrayMessage> {
    if the_rings_carry_messages() {
        let ring = &the_run_facts().tray_ring;
        return std::iter::from_fn(|| ring.pop())
            .filter_map(|slot| slot.as_tray())
            .collect();
    }

    let Ok(receiver) = TRAY_CHANNEL.receiver.lock() else {
        return Vec::new();
    };

    std::iter::from_fn(|| receiver.try_recv().ok()).collect()
}

/// Wait for a tray message, or for the same time out, whichever comes first.
///
/// This is the hook loop's sleep, and it is a wait on the channel's event rather than a plain sleep for
/// the reason the preview loop's own wait is: a message is answered where it lands rather than at the
/// end of whatever a loop had decided to sit out, and the interval is still exactly the interval when
/// nothing arrives. There is no message queue to wake for as well — the hook's thread pumps no window
/// messages, its hook callbacks arriving on the two threads that pump one — so this is one kernel wait
/// and nothing else.
pub(crate) fn wait_for_the_tray(wait_ms: u64) {
    let event = tray_channel_event();
    unsafe {
        let _ = WaitForSingleObject(event, wait_ms as u32);
        let _ = ResetEvent(event);
    }
}

/// Write one line about what a click in the listing did to a pinned window, from the preview side.
///
/// The line belongs to the hook's own trace file and is written by the loop that owns it, so what
/// travels is the line and not a call: the gate is read here, on the side that pays for building it,
/// and a run that asked for no trace sends nothing at all.
pub(crate) fn note_a_pin_click(line: String) {
    if std::env::var_os("RHP_HOOK_TRACE").is_some() || std::env::var_os("RHP_PIN_TRACE").is_some() {
        send_tray(TrayMessage::PinClick(line));
    }
}

/// A pin was asked to come down, by the tray side (previews were switched off, or the trigger key is
/// holding them back) or by the resumption of the machine from sleep. What a pin *is* belongs to the
/// preview side, so this is a request rather than a take-down: the loop ends it on its next tick, through
/// the same path its own close button takes (see `pin_lifecycle`).
pub(crate) static PIN_END_REQUESTED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_end_requested);

/// The pin's menu was asked to come down, by the hook, because a press landed on a window that is not the
/// pin's own. The pin window is `WS_NOACTIVATE` and holds no capture, so a press on another window never
/// reaches its procedure and the hook's poll is the only side that sees it. Only the menu goes: the pin is
/// left standing (see `pin_menu::PIN_MENU_DISMISS_REQUESTED`).
pub(crate) static PIN_MENU_DISMISS_REQUESTED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_menu_dismiss_requested);

/// Whether a press was made on the pin's own menu, asked of by the hook once a tick and cleared on read:
/// the menu's window is the preview side's, and what a press on it means is decided there (see
/// `pin_menu::take_pin_menu_pressed`).
pub(crate) static PIN_MENU_PRESSED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_menu_pressed);

/// Whether a pin has been closed since this was last asked, cleared on read. The hook reads it once per
/// tick to know that what is under the pointer is a hover it has not answered yet: the file it was on
/// when the pin went up is not a file the pointer has left and come back to, and treating it as one would
/// hold the next preview back for the re-hover delay (see `pin_window::PIN_RESUMED`).
pub(crate) static PIN_RESUMED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_resumed);

/// Whether the pin that came down did so because its file was handed off to another program rather than
/// closed by the user. The hook reads it beside `PIN_RESUMED`, and what it answers is the opposite: a pin
/// that was closed is a pointer on something new, while a pin that was handed off is a hand that has left
/// for another program, and a preview raised over it is a card the click did not mean (see
/// `pin_window::PIN_HANDED_OFF`).
pub(crate) static PIN_HANDED_OFF: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_handed_off);

/// Whether a preview is pinned: a window of its own with a caption, which stays until it is closed,
/// collapsed into its bubble included.
///
/// It is the fact the hook's whole tick is arranged around — while it is true the hover machinery is
/// quiet, the stray-player sweep is held, and the trigger key means nothing — and it used to be asked
/// of the preview thread through a lock, which is a hook that stops answering Explorer behind a preview
/// thread that has stopped turning. This is the published copy written beside the state it copies (see
/// `pin_window::PIN_UP`, where it is written).
pub(crate) static PIN_UP: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_up);

/// Whether a preview is pinned, answered without a lock and without waiting for one (see `PIN_UP`).
///
/// **Every live block is asked**, because a pin is one window of the run's wherever it stands: a pin
/// detached into a window of its own still holds the hovers back, and a viewer that took its place in
/// the ring is a viewer with no pin on screen. A block whose viewer process has gone is no block at
/// all (see `SeamFacts::blocks`), so a viewer that crashed with its pin up cannot hold every preview
/// back for the rest of the run.
pub(crate) fn the_pin_is_up() -> bool {
    the_pin_block().is_some()
}

/// Whether a cold pin press is owed a promotion through its synthetic hover (see
/// `event_loop::cold_promote_owed`). The hook asks this before its held-back one-shot hide runs, so
/// the hide cannot take the hover down — and move `HIDDEN_EPOCH` under its load — before that press
/// settles into the pin it is owed.
pub(crate) static COLD_PIN_PROMOTION_OWED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.cold_pin_promotion_owed);

/// Publish whether a cold pin press is owed a promotion through its synthetic hover.
pub(crate) fn publish_cold_pin_promotion_owed(owed: bool) {
    COLD_PIN_PROMOTION_OWED.store(owed, Ordering::Release);
}

/// Whether a cold pin press is owed a promotion through its synthetic hover (see
/// `COLD_PIN_PROMOTION_OWED`).
pub(crate) fn a_cold_pin_promotion_is_owed() -> bool {
    COLD_PIN_PROMOTION_OWED.load(Ordering::Acquire)
}

/// The block a pin is up in, or nothing where no pin is up: the block whose `pin_up` is set (see
/// `PIN_UP`).
///
/// **A fact about a pin is asked of this block and of no other.** A viewer that is not the pin's — one
/// that left the ring with the window it detached, one begun for the hovers after it — publishes facts
/// of its own that a pin is nothing to do with, and reading the first of those that answers is a fact
/// about one window answered by another (see `pin_is_on_its_way_to` and `pinned_path`). A window of its
/// own publishes no pin of the tray's at all (see `app::detach`), which is what leaves this answering
/// nothing for it.
fn the_pin_block() -> Option<&'static ViewerFacts> {
    asked_blocks()
        .iter()
        .flatten()
        .copied()
        .find(|block| PIN_UP.in_block(block).load(Ordering::Acquire))
}

/// Take a flag one viewer set about its own pin, from whichever block of the run set it: a pin is one
/// window of the run's wherever it stands, and a flag is said once (see `PIN_RESUMED`).
pub(crate) fn take_a_pin_flag(flag: &Fact<AtomicBool>) -> bool {
    asked_blocks()
        .iter()
        .flatten()
        .any(|block| flag.in_block(block).swap(false, Ordering::AcqRel))
}

/// The window of `window` that a block published, where one did (see `PIN_BUBBLE_HWND`).
///
/// **The block whose pin is up is asked first**: a stale handle left by a block with no pin up
/// must not stand in for the standing pin's own window. Where that pin has no such window — a
/// bubble or a menu is only up when one is — the other blocks are asked too, because a detached
/// window of the run is a window of the pin's own that publishes its bubble and menu while no
/// `PIN_UP` of the tray's is up.
fn a_window_of_the_pin(window: &Fact<AtomicIsize>) -> isize {
    if let Some(block) = the_pin_block() {
        let handle = window.in_block(block).load(Ordering::Acquire);
        if handle != 0 {
            return handle;
        }
    }

    asked_blocks()
        .iter()
        .flatten()
        .map(|block| window.in_block(block).load(Ordering::Acquire))
        .find(|handle| *handle != 0)
        .unwrap_or(0)
}

/// The window a collapsed pin leaves on screen: the circle the whole of a pin is hidden behind, which
/// carries the pin's own menu in the same window.
///
/// Published by the preview thread and read by the hook, for the same reason `PIN_UP` is: a press the
/// hook reads on the tick after a row of that menu was pressed landed on the panel, and the window under
/// the pointer is how that press is told from one on the file the panel covers (see
/// `window_state::bubble_window_is_at`).
pub(crate) static PIN_BUBBLE_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_bubble_hwnd);

/// The window a standing pin's own menu is drawn in, published beside the bubble and read by the same
/// press (see `PIN_BUBBLE_HWND`).
pub(crate) static PIN_MENU_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_menu_hwnd);

/// The window a collapsed pin of this run is hidden behind, or zero where no pin is collapsed (see
/// `PIN_BUBBLE_HWND`).
pub(crate) fn the_bubble_window() -> isize {
    a_window_of_the_pin(&PIN_BUBBLE_HWND)
}

/// The window a standing pin's own menu of this run is drawn in, or zero where none is (see
/// `PIN_MENU_HWND`).
pub(crate) fn the_menu_window() -> isize {
    a_window_of_the_pin(&PIN_MENU_HWND)
}

/// The file a pin has been asked for and is not showing yet, as a fingerprint, or `0` for none.
///
/// **The file itself cannot be published here.** A `PathBuf` behind a lock is an allocation and a wait
/// on a path the hook asks every time it offers a pick, and the hook may have neither; so what crosses
/// is the number a hash of the path comes to, and the hook hashes the path it is holding and compares
/// it. What the answer is for is one press: a press on the file the pin is already on its way to is not
/// another file, and read as one it restarts the swap the pin is waiting on (see
/// `update_pinned_preview`).
///
/// shortcut: two spellings of one file — a case difference, a short name — hash apart, and the cost is a
/// press answered as a new pick, which is what it was before this was published at all. Upgrade to a
/// published path if a user ever meets it.
pub(crate) static PIN_FILE_IN_FLIGHT: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_file_in_flight);

/// Note the file a pin is now on its way to, or `None` where nothing is in flight any more.
pub(crate) fn publish_the_pin_file_in_flight(path: Option<&Path>) {
    PIN_FILE_IN_FLIGHT.store(path.map_or(0, fingerprint_of), Ordering::Release);
}

/// Whether `path` is the file the pin is already on its way to (see `PIN_FILE_IN_FLIGHT`).
///
/// **Asked of the pin's own block and of no other** (see `the_pin_block`): the flag is the pin's, and a
/// block that holds one with no pin up — a window that left the ring mid-load — would otherwise answer
/// for a pin that has nothing in flight at all, which is every pick of that file refused in silence.
pub(crate) fn pin_is_on_its_way_to(path: &Path) -> bool {
    let wanted = fingerprint_of(path);

    the_pin_block()
        .is_some_and(|block| PIN_FILE_IN_FLIGHT.in_block(block).load(Ordering::Acquire) == wanted)
}

/// The window a pin is to be put behind, published by the hook and taken by the viewer that holds the
/// pin: zero for nothing asked (see `ask_the_pin_to_go_behind`).
///
/// It crosses because the two halves of the decision are on different sides: the hook is what watches the
/// foreground every tick and knows the user has come back to the listing, and the window is the pin's, so
/// the bringing-forward-or-behind is the viewer's own (see `pin_lifecycle::lower_pinned_preview`).
pub(crate) static PIN_BEHIND_ASK: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_behind_ask);

/// Ask the pin to put itself behind `window`, from any thread: the hook's answer to the user coming
/// back to the listing the pin is standing over, which is a question only the window that holds the pin
/// can answer (see `pin_lifecycle::lower_pinned_preview`).
///
/// **Every block is asked**, the way a press and an end are: a pin is one window of the run's wherever
/// it stands, a window of its own included, and the viewer that holds it is the one that acts on this (see
/// `note_a_pin_press`). A viewer with no pin spends it and puts nothing anywhere (see the preview loop).
pub(crate) fn ask_the_pin_to_go_behind(window: isize) {
    ask_the_pin_to_go_behind_in(asked_blocks(), window);
}

/// Ask the pin to go behind `window` in `blocks` (see `ask_the_pin_to_go_behind`).
fn ask_the_pin_to_go_behind_in(
    blocks: [Option<&'static ViewerFacts>; SEAM_VIEWERS],
    window: isize,
) {
    for block in blocks.iter().flatten() {
        PIN_BEHIND_ASK
            .in_block(block)
            .store(window, Ordering::Release);
    }
}

/// The window the pin was last asked to go behind, taken, or nothing where nothing was asked (see
/// `ask_the_pin_to_go_behind`).
///
/// Draining is the pin's own block's, which is this process's where this process holds the pin: two
/// windows of a run standing would otherwise take each other's asks, and the pin that was asked would
/// never hear it.
pub(crate) fn take_the_pin_behind_ask() -> Option<isize> {
    let window = PIN_BEHIND_ASK.swap(0, Ordering::AcqRel);

    (window != 0).then_some(window)
}

/// Publish the file a pin is showing, or `None` where no pin is up: the one fact here that is a name
/// rather than a number.
///
/// **A path is what the side that asks what is pinned cannot do without.** The update road a pin stands
/// for — a click on the listing swaps the file in the window — is a comparison of the picked file against
/// the pinned one, and a file stepped onto a standing pin never passes through an install. So the name is
/// written where it changes, in one fixed buffer of UTF-16 units, with a count that says how much of the
/// buffer it is and a count of the writes so that a reader can tell a name it read whole from one it read
/// while it was being written.
///
/// shortcut: a path longer than the buffer is published as no path, which leaves the asking side with
/// nothing rather than with another file's name — the update road is then off for that pin; upgrade if a
/// user ever meets a path that long.
pub(crate) fn publish_the_pinned_path(path: Option<&Path>) {
    // A window of its own publishes none of the tray's: the file was unpublished when the pin was
    // detached, and one swapped into the window afterwards does not publish it again (see
    // `app::detach::is_detached`).
    if crate::app::detach::is_detached() {
        return;
    }

    let facts = the_serving_facts();
    // Odd for the length of the write: a reader that sees the count move reads the name again on its next
    // tick rather than acting on the two halves of two names.
    facts.pin_path_writing.fetch_add(1, Ordering::AcqRel);

    let mut len = 0;
    let fits =
        path.is_some_and(|path| path.as_os_str().encode_wide().count() <= SEAM_PIN_PATH_UNITS);
    if let Some(path) = path.filter(|_| fits) {
        for unit in path.as_os_str().encode_wide() {
            facts.pin_path[len].store(u32::from(unit), Ordering::Relaxed);
            len += 1;
        }
    }

    facts.pin_path_len.store(len as u32, Ordering::Release);
    facts.pin_path_writing.fetch_add(1, Ordering::Release);
}

/// The file a pin is showing, as the side that owns the pin published it, or `None` where no pin is up or
/// the name was being written when it was asked for (see `publish_the_pinned_path`).
///
/// **The pin's own block is asked and no other** (see `the_pin_block`): a name is a fact of the window
/// that holds the pin, and a block that is not that window's holds a name of some other window's — the
/// window that took the pin at its detach published no name of its own to be read here (see
/// `app::detach`).
pub(crate) fn pinned_path() -> Option<PathBuf> {
    the_pin_block()
        .and_then(a_pinned_path_and_writing_of)
        .and_then(|(_, path)| path)
}

/// A reader of the file a pin is showing for a caller that asks every tick: the name is only
/// decoded when the pin's block or its seqlock write count has moved since the last read, so an
/// unchanged path costs two atomic loads rather than a `PathBuf` allocation (see `pinned_path`
/// and `publish_the_pinned_path`).
#[derive(Default)]
pub(crate) struct PinnedPathReader {
    seen: Option<(usize, u32)>,
    path: Option<PathBuf>,
}

impl PinnedPathReader {
    /// Re-read the published pin path if the pin's block or its write count has changed, and
    /// otherwise keep the name decoded on the last read.
    pub(crate) fn refresh(&mut self) {
        self.refresh_from(the_pin_block());
    }

    fn refresh_from(&mut self, block: Option<&ViewerFacts>) {
        let Some(facts) = block else {
            self.seen = None;
            self.path = None;
            return;
        };

        let block_id = facts as *const ViewerFacts as usize;
        let writing = facts.pin_path_writing.load(Ordering::Acquire);
        if self.seen == Some((block_id, writing)) {
            return;
        }

        match a_pinned_path_and_writing_of(facts) {
            Some((writing, path)) => {
                self.seen = Some((block_id, writing));
                self.path = path;
            }
            None => {
                // A writer held the seqlock odd for every retry: answer nothing this tick and
                // read the seam again on the next one.
                self.seen = None;
                self.path = None;
            }
        }
    }

    /// The file the pin is showing as of the last `refresh`, or `None` where no pin is up or
    /// the name was being written when it was asked for.
    pub(crate) fn current(&self) -> Option<&Path> {
        self.path.as_deref()
    }

    /// Drop the cached name so the next refresh reads the seam afresh.
    pub(crate) fn invalidate(&mut self) {
        self.seen = None;
        self.path = None;
    }
}

/// Bounded retry limit for seqlock readers under concurrent writes.
const SEQLOCK_MAX_ATTEMPTS: usize = 64;

fn seqlock_backoff(attempt: usize) {
    if attempt & 7 == 7 {
        std::thread::yield_now();
    } else {
        std::hint::spin_loop();
    }
}

/// The name the block `facts` holds, together with the write count the whole read was made
/// at, retrying on concurrent writes up to `SEQLOCK_MAX_ATTEMPTS`; `None` where every attempt
/// saw a writer mid-update (see `a_pinned_path_of`).
fn a_pinned_path_and_writing_of(facts: &ViewerFacts) -> Option<(u32, Option<PathBuf>)> {
    let mut units = [0u16; SEAM_PIN_PATH_UNITS];
    for attempt in 0..SEQLOCK_MAX_ATTEMPTS {
        let before = facts.pin_path_writing.load(Ordering::Acquire);
        if before & 1 == 1 {
            seqlock_backoff(attempt);
            continue;
        }

        let len = facts.pin_path_len.load(Ordering::Acquire) as usize;
        if len == 0 || len > SEAM_PIN_PATH_UNITS {
            if facts.pin_path_writing.load(Ordering::Acquire) != before {
                seqlock_backoff(attempt);
                continue;
            }
            return Some((before, None));
        }

        for (at, slot) in units[..len].iter_mut().enumerate() {
            *slot = facts.pin_path[at].load(Ordering::Relaxed) as u16;
        }
        std::sync::atomic::fence(Ordering::Acquire);
        if facts.pin_path_writing.load(Ordering::Acquire) != before {
            seqlock_backoff(attempt);
            continue;
        }

        return Some((
            before,
            Some(PathBuf::from(OsString::from_wide(&units[..len]))),
        ));
    }

    None
}

/// The name the block `facts` holds, retrying on concurrent writes up to `SEQLOCK_MAX_ATTEMPTS`.
#[cfg(test)]
fn a_pinned_path_of(facts: &ViewerFacts) -> Option<PathBuf> {
    a_pinned_path_and_writing_of(facts).and_then(|(_, path)| path)
}

/// Publish the file under the pointer, or `None` where the pointer is on no file: what a pin press names
/// when there is no preview on screen to take up (see `take_the_pointer_file`).
///
/// **The hook resolves it and the viewer pins it, and only one of them may.** A press is counted by a hook
/// callback that has no window and no media, and what a pin is built from is the viewer's — so the name
/// crosses, in the shape `publish_the_pinned_path` writes its own in. It is *taken* rather than read on
/// the far side: a name left standing is a press with nothing under it pinning the file the last press was
/// over.
///
/// **It is the block the hovers are served from and no other** (see `the_serving_facts`): the file under the
/// pointer is the serving viewer's question wherever a pin stands, which is why this is a `Fact` rather than
/// a `RunFact`.
///
/// shortcut: a path longer than the buffer is published as no path, which is a press that does nothing
/// rather than one that pins another file's name; upgrade if a user ever meets a path that long.
pub(crate) fn publish_the_pointer_file(path: Option<&Path>) {
    let facts = the_serving_facts();
    // Odd for the length of the write, as `publish_the_pinned_path` is: a reader that sees the count move
    // takes nothing rather than half of one name and half of another.
    facts.pointer_path_writing.fetch_add(1, Ordering::AcqRel);

    let mut len = 0;
    let fits =
        path.is_some_and(|path| path.as_os_str().encode_wide().count() <= SEAM_POINTER_PATH_UNITS);
    if let Some(path) = path.filter(|_| fits) {
        for unit in path.as_os_str().encode_wide() {
            facts.pointer_path[len].store(u32::from(unit), Ordering::Relaxed);
            len += 1;
        }
    }

    facts.pointer_path_len.store(len as u32, Ordering::Release);
    facts.pointer_path_writing.fetch_add(1, Ordering::Release);
}

/// The file under the pointer, taken: `None` where there is none, or where the name was being written when
/// it was asked for (see `publish_the_pointer_file`).
///
/// **Taken, so a stale name can never be pinned twice.** The hook publishes one on the tick a press was
/// counted and the loop reads it on a tick of its own, so the two are never the same instant; an ask that
/// had already been answered is not one to answer again.
pub(crate) fn take_the_pointer_file() -> Option<PathBuf> {
    take_pointer_file_from(the_serving_facts())
}

fn take_pointer_file_from(facts: &ViewerFacts) -> Option<PathBuf> {
    let mut units = [0u16; SEAM_POINTER_PATH_UNITS];
    for attempt in 0..SEQLOCK_MAX_ATTEMPTS {
        let before = facts.pointer_path_writing.load(Ordering::Acquire);
        if before & 1 == 1 {
            seqlock_backoff(attempt);
            continue;
        }

        let len = facts.pointer_path_len.load(Ordering::Acquire) as usize;
        if len == 0 || len > SEAM_POINTER_PATH_UNITS {
            if facts.pointer_path_writing.load(Ordering::Acquire) != before {
                seqlock_backoff(attempt);
                continue;
            }
            return None;
        }

        for (at, slot) in units[..len].iter_mut().enumerate() {
            *slot = facts.pointer_path[at].load(Ordering::Relaxed) as u16;
        }
        std::sync::atomic::fence(Ordering::Acquire);
        if facts.pointer_path_writing.load(Ordering::Acquire) != before {
            seqlock_backoff(attempt);
            continue;
        }

        // Only clear len if still matching our read, so a concurrent newer publish is not erased.
        let _ = facts.pointer_path_len.compare_exchange(
            len as u32,
            0,
            Ordering::AcqRel,
            Ordering::Acquire,
        );
        return Some(PathBuf::from(OsString::from_wide(&units[..len])));
    }

    None
}

/// The number a path is published as, asked the same way on both sides so that the two answers are the
/// same answer (see `PIN_FILE_IN_FLIGHT`).
///
/// A path that hashes to nothing is published as nothing in flight: the press that costs is a pick
/// offered twice, and the other way round — nothing in flight read as a file — is a pick dropped.
fn fingerprint_of(path: &Path) -> u64 {
    use std::hash::{Hash, Hasher};

    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    path.hash(&mut hasher);
    hasher.finish().max(1)
}

/// A box on the screen published whole, and read without a lock: the one fact here that does not fit an
/// atomic on its own.
///
/// Four edges are 128 bits and an atomic is 64, so the box is packed — four signed 16-bit fields in one
/// word — rather than published edge by edge. The reader is why: the wheel hook runs inside a
/// system-wide callback that every wheel message on the desktop waits for, and a box read half from one
/// publish and half from the next could claim a notch over a listing no preview covers, or refuse one
/// over a preview that does. The coordinate space is Windows' own, which is a 16-bit one in each axis —
/// the virtual screen is at most 32768 pixels across and its origin no further out than that — so a box
/// that somehow did not fit is published as no box at all, which costs a notch and never claims one.
/// the notch that was refused, which is never a notch claimed twice.
///
/// It is a handle over that word rather than the word itself, for the reason a `Fact` is (see
/// `ViewerFacts`): the packing below is this type's, and where the packed word lives is a block's.
pub(crate) struct PublishedRegion {
    home: fn(&'static ViewerFacts) -> &'static AtomicU64,
    /// Whether the wheel hook scans this region: the seven boxes a notch can be claimed
    /// in (see `a_wheel_region_is_published`).
    wheel: bool,
}

/// What a `PublishedRegion` holds where it names no box. It decodes to `(-1, -1, -1, -1)`, an empty box
/// no point is inside, so even a box of its own that happened to pack to this answers the same way.
const NO_REGION: u64 = u64::MAX;

impl PublishedRegion {
    const fn of(home: fn(&'static ViewerFacts) -> &'static AtomicU64) -> Self {
        Self { home, wheel: false }
    }

    const fn of_wheel_region(home: fn(&'static ViewerFacts) -> &'static AtomicU64) -> Self {
        Self { home, wheel: true }
    }

    /// This box's word, in the block the hovers are served from (see `the_serving_facts`).
    fn cell(&self) -> &'static AtomicU64 {
        (self.home)(the_serving_facts())
    }

    /// Publish `region` whole, or withdraw the box where there is none.
    pub(crate) fn publish(&self, region: Option<(i32, i32, i32, i32)>) {
        let packed = pack_a_box(region);
        let previous = self.cell().swap(packed, Ordering::AcqRel);
        if self.wheel && previous != packed {
            sync_wheel_region_bit_for(the_serving_facts());
        }
    }

    /// The box as it was last published, or `None` where there is none.
    pub(crate) fn get(&self) -> Option<(i32, i32, i32, i32)> {
        unpack_a_box(self.cell().load(Ordering::Acquire))
    }

    /// This box's word, in the block `block` is (see `Fact::in_block`).
    pub(crate) fn in_block(&self, block: &'static ViewerFacts) -> &'static AtomicU64 {
        (self.home)(block)
    }

    /// The viewer of this run whose copy of this box stands over `point`, if one does: the window a notch
    /// turned at `point` was turned over, and the block it is counted into (see `wheel_input`).
    ///
    /// **The window and the count are one answer**, which is why the block is answered rather than the
    /// box: a notch over a detached pin is that window's, and a fresh viewer standing beside it publishes
    /// no box over the point at all.
    pub(crate) fn the_block_over(&self, point: (i32, i32)) -> Option<&'static ViewerFacts> {
        let (x, y) = point;

        asked_blocks().iter().flatten().copied().find(|block| {
            unpack_a_box((self.home)(block).load(Ordering::Acquire)).is_some_and(
                |(left, top, right, bottom)| x >= left && x < right && y >= top && y < bottom,
            )
        })
    }
}

/// Update the run's wheel-region bit for `block` after one of its wheel boxes was
/// published, withdrawn, or reset with the block.
fn sync_wheel_region_bit_for(block: &ViewerFacts) {
    let run = the_run_facts();
    let Some(index) = run
        .viewers
        .iter()
        .position(|slot| std::ptr::eq(slot, block))
    else {
        return;
    };
    let bit = 1u32 << index;
    if block.a_wheel_region_is_published() {
        run.wheel_region_blocks.fetch_or(bit, Ordering::AcqRel);
    } else {
        run.wheel_region_blocks.fetch_and(!bit, Ordering::AcqRel);
    }
}

/// Whether any viewer block has a wheel region published: the wheel hook's one-load
/// gate before it scans blocks × regions for a notch (see `wheel_input`).
pub(crate) fn a_wheel_region_is_published() -> bool {
    the_run_facts().wheel_region_blocks.load(Ordering::Acquire) != 0
}

/// `region` as the one word `PublishedRegion` keeps it in, or `NO_REGION` where there is none to pack:
/// a box with an edge outside the 16-bit screen this is packed in is published as no box at all.
fn pack_a_box(region: Option<(i32, i32, i32, i32)>) -> u64 {
    region
        .and_then(|(left, top, right, bottom)| {
            let edge = |value: i32| i16::try_from(value).ok().map(|value| value as u16 as u64);
            Some(edge(left)? | edge(top)? << 16 | edge(right)? << 32 | edge(bottom)? << 48)
        })
        .unwrap_or(NO_REGION)
}

/// The box `packed` holds, or `None` where it holds none.
fn unpack_a_box(packed: u64) -> Option<(i32, i32, i32, i32)> {
    if packed == NO_REGION {
        return None;
    }

    let edge = |shift: u32| ((packed >> shift) as u16 as i16) as i32;
    Some((edge(0), edge(16), edge(32), edge(48)))
}

/// The box a wheel notch over a pin's volume control belongs to: the open popup's panel and the button
/// it hangs from, or just the button while it is closed.
pub(crate) static PIN_VOLUME_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_volume_region);

/// The box a wheel notch over a pin's pace control belongs to: the open popup's panel and the button
/// it hangs from, or just the button while it is closed (see `PIN_VOLUME_REGION`).
///
/// It is asked of before `PIN_ZOOM_REGION`, and that order is the whole of the picture's own lockout:
/// the box published there is the whole pin, so a notch over a panel floating on the picture is the
/// pace's and never the zoom's (see `wheel_input::pin_takes_the_wheel`).
pub(crate) static PIN_FPS_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_fps_region);

/// The box a wheel notch over a scrollable text preview belongs to: the journey from where the hover was
/// opened to the preview itself, or the pinned window's box where what is pinned is a page.
pub(crate) static TEXT_SCROLL_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.text_scroll_region);

/// The same box for a page that fits the one it is drawn in: there is no scroll there for Explorer to
/// lose, so a `Ctrl` and a wheel over one is the page's own size rather than its place (see
/// `text_size_after_notches`).
pub(crate) static TEXT_SIZE_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.text_size_region);

/// The box of a pinned picture, which a notch zooms.
pub(crate) static PIN_ZOOM_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_zoom_region);

/// The band a pinned model is drawn in, which a notch is handed to the model's own camera for.
pub(crate) static MODELS_BAND: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.models_band);

/// The band a pinned sound's card grows under it, which a notch steps its rows by.
pub(crate) static PIN_PLAYLIST_BAND: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_playlist_band);

/// The box the pin's window stands in, published once a tick and read by the hook's own press reads: a
/// press inside it is the pin's own whatever is under the point, and a pin dragged under a hand that did
/// not move is a box that changed (see `preview_window_rect`).
pub(crate) static PIN_WINDOW_BOX: PublishedRegion =
    PublishedRegion::of(|facts| &facts.pin_window_box);

/// The box the pin's window stands in, or nothing where no pin is up: the box a press is measured against
/// (see `PIN_WINDOW_BOX`).
///
/// It is published rather than read off the desktop because the window is not this process's: a handle
/// belongs to the process that made it, and what the hook needs is where that window is, not its handle.
/// **The block whose pin is up answers and no other**: a box published by a block with no pin up —
/// a viewer that has left the ring with its detached window, or one whose pin has ended — must not
/// shadow the standing pin. Only where no `PIN_UP` block exists (a detached viewer's own hook, or a
/// single-process hover) is every block asked.
pub(crate) fn preview_window_rect() -> Option<(i32, i32, i32, i32)> {
    if let Some(block) = the_pin_block() {
        return unpack_a_box(PIN_WINDOW_BOX.in_block(block).load(Ordering::Acquire));
    }

    asked_blocks()
        .iter()
        .flatten()
        .find_map(|block| unpack_a_box(PIN_WINDOW_BOX.in_block(block).load(Ordering::Acquire)))
}

/// Notches turned over that band and not yet handed to the model: how many, and the screen point the last
/// one was turned at, packed as two 16-bit fields.
///
/// **A value rather than a message, and the one place here where that matters**: a notch is counted inside
/// `wheel_hook_proc`, the system-wide mouse callback every mouse message on the desktop waits for, so what
/// is written there is an atomic and nothing else — a channel send would be the first lock and the first
/// allocation on that path. The two are one fact in two atomics, and only the count is exact: the point is
/// the last one turned and is asked of the engine only to clamp the notch into its own client, so a point
/// paired with a notch turned a hair earlier answers the same way.
pub(crate) static MODELS_NOTCHES: Fact<AtomicI32> = Fact::of(|facts| &facts.models_notches);
pub(crate) static MODELS_NOTCH_POINT: Fact<AtomicU64> = Fact::of(|facts| &facts.models_notch_point);

/// Hand a notch turned over a pinned model's band to the model — f3d's wheel is its camera's zoom, so the
/// notch is the engine's and nothing of this app's (see `MODELS_BAND` and `f3d_player`).
///
/// The count is added and the loop woken; what the engine's window is and where its client is are asked on
/// the loop's own thread, where the answer may be looked up (see `take_the_models_notch`). It is counted
/// in the block whose band the notch was turned over, and in no other: the model it is for is that
/// window's, and a viewer whose tick never publishes a band has no notch to hand anybody.
pub(crate) fn post_a_notch_to_the_model(block: &'static ViewerFacts, x: i32, y: i32, notches: i32) {
    let (Ok(x), Ok(y)) = (i16::try_from(x), i16::try_from(y)) else {
        // A point that is not inside a screen this app can name is not a notch over anything of its own:
        // the box it was turned in was read off the same desktop, so this is a display that moved between
        // the two readings rather than a notch to post anywhere.
        return;
    };

    MODELS_NOTCH_POINT
        .in_block(block)
        .store(x as u16 as u64 | (y as u16 as u64) << 16, Ordering::Release);
    MODELS_NOTCHES
        .in_block(block)
        .fetch_add(notches, Ordering::AcqRel);
    wake_preview_loop();
}

/// The notches waiting to be handed to the model, and the point the last of them was turned at (see
/// `MODELS_NOTCHES`).
pub(crate) fn take_the_models_notch() -> Option<((i32, i32), i32)> {
    let notches = MODELS_NOTCHES.swap(0, Ordering::AcqRel);
    if notches == 0 {
        return None;
    }

    let point = MODELS_NOTCH_POINT.load(Ordering::Acquire);
    let edge = |shift: u32| ((point >> shift) as u16 as i16) as i32;
    Some(((edge(0), edge(16)), notches))
}

/// The monotonic number of the last pin-key press counted (see `note_a_pin_press`).
///
/// **`PIN_PRESSES` cannot say whether a press has been answered**, because the preview loop swaps the
/// count to zero as it drains it: a cold press drained before the Explorer hook has named the file under
/// the pointer is a press with nothing to pin, and the hook names it a tick later. A number only ever
/// added to can: the hook counts the press beside it and notes the number it answered with the pointer's
/// file (see `PIN_PRESS_ANSWERED_SEQ`), so the loop waits for an answer covering the press it has taken
/// instead of taking an empty pointer file and dropping the press.
pub(crate) static PIN_PRESS_SEQ: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_seq);

/// The last `PIN_PRESS_SEQ` the Explorer hook answered with the file under the pointer (see
/// `note_pin_press_answered`).
pub(crate) static PIN_PRESS_ANSWERED_SEQ: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.pin_press_answered_seq);

/// The press-time snapshot fields of the last counted pin-key press (see `note_a_pin_press_at`).
static PIN_PRESS_KEYBOARD_LAST: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_keyboard_last);
static PIN_PRESS_EXPLORER_FG: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_explorer_fg);
static PIN_PRESS_POINT: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_point);
static PIN_PRESS_WHEEL_TICK: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_wheel_tick);
static PIN_PRESS_HAS_SNAPSHOT: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_has_snapshot);

/// The click-event fields of the last pick click the mouse hook counted (see `note_a_click`).
static CLICK_TICKET: RunFact<AtomicU64> = RunFact::of(|facts| &facts.click_ticket);
static CLICK_POINT: RunFact<AtomicU64> = RunFact::of(|facts| &facts.click_point);
static CLICK_OUTSIDE_OURS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.click_outside_ours);

/// Pin-key presses seen since this was last drained, one per press of the key or of the mouse button it
/// is bound to.
///
/// Both low-level hooks count it — the keyboard hook for keys, and the mouse hook for `mouse3` through
/// `mouse5`, which never reach the keyboard — and the preview loop drains it once a tick. It is here
/// rather than beside the counter it is added to because its reader is the other side.
///
/// **It is one of the two facts the tray writes into every block a viewer stands in** (see
/// `note_a_pin_press`), because the press is the run's and what it means is each window's own: the pin
/// it raises is the hover's, and the bubble it brings back is the pin's that has one.
pub(crate) static PIN_PRESSES: Fact<AtomicU32> = Fact::of(|facts| &facts.pin_presses);

/// Preview-shortcut presses seen over Explorer since this was last drained.
///
/// The run's own rather than a block's: the setting a press turns is one setting, and a count in every
/// block would be a preview loop reading it in each of the windows standing, which is finding the flip
/// made twice (see `preview_toggle_presses_pending`).
pub(crate) static TOGGLE_PRESSES: RunFact<AtomicU32> = RunFact::of(|facts| &facts.toggle_presses);

/// Wheel notches turned where no preview claimed them, counted by the run's one wheel hook.
///
/// **The hook and the loop that reads this are in two processes.** The wheel watcher is the viewer's, a
/// hook being a process's own, and the loop that re-resolves the item under a parked pointer after a
/// scroll is the tray's (see `shell::wheel_input`): a count kept beside the hook is one no other process
/// can see, which is a scroll that refreshes nothing. So it is the run's own count, written by whichever
/// process holds the hook.
pub(crate) static WHEEL_TICKS: RunFact<AtomicU64> = RunFact::of(|facts| &facts.wheel_ticks);

/// Whether the Explorer hook loop is in its idle backoff wait (see `main_loop`).
///
/// The run's own rather than a block's: the mouse hook lives in the viewer process while
/// the loop that backs off is the tray's, so the hook reads and clears this fact and wakes
/// the loop through the tray event. Only an edge that arrives while it is set signals the
/// event; the swap that clears it is what keeps every mouse pixel from calling `SetEvent`.
pub(crate) static HOOK_IDLE_BACKED_OFF: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.hook_idle_backed_off);

/// Publish that the Explorer hook is entering or leaving its idle backoff wait.
pub(crate) fn set_hook_idle_backed_off(backed_off: bool) {
    HOOK_IDLE_BACKED_OFF.store(backed_off, Ordering::Release);
}

/// Clear the idle-backoff flag and answer whether it had been set (see `main_loop`).
pub(crate) fn clear_hook_idle_backed_off() -> bool {
    HOOK_IDLE_BACKED_OFF.swap(false, Ordering::AcqRel)
}

/// Whether the Explorer hook is currently backed off (see `HOOK_IDLE_BACKED_OFF`).
pub(crate) fn the_hook_is_idle_backed_off() -> bool {
    HOOK_IDLE_BACKED_OFF.load(Ordering::Acquire)
}

/// Wake the Explorer hook if it is in its idle backoff wait, clearing the flag so only
/// the edge that found it set signals the tray event. Called from the mouse and keyboard
/// hooks, which live in either process, so one load is the whole cost on an active hook.
pub(crate) fn wake_the_hook_if_idle_backed_off() {
    if !the_hook_is_idle_backed_off() {
        return;
    }
    if clear_hook_idle_backed_off() {
        wake_tray();
    }
}

/// Count one wheel notch for the run (see `WHEEL_TICKS`).
pub(crate) fn count_a_wheel_notch() {
    WHEEL_TICKS.fetch_add(1, Ordering::Relaxed);
}

/// Wheel notches the run's hook has seen so far (see `WHEEL_TICKS`).
pub(crate) fn wheel_ticks_seen() -> u64 {
    WHEEL_TICKS.load(Ordering::Relaxed)
}

/// The ticket the next keyboard or mouse action is numbered with (see
/// `note_a_keyboard_navigation_action` and `note_a_mouse_action`).
pub(crate) static INPUT_ACTION_TICKET: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.input_action_ticket);

/// The ticket of the last keyboard navigation action over a listing (see
/// `note_a_keyboard_navigation_action`).
pub(crate) static LAST_KEYBOARD_ACTION: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_keyboard_action);

/// The ticket of the last mouse action (see `note_a_mouse_action`).
pub(crate) static LAST_MOUSE_ACTION: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_mouse_action);

/// The ticket of the last selection or focus change a listing reported after applying input (see
/// `explorer_hook::selection_events` and `note_a_listing_selection_event`).
pub(crate) static SELECTION_EVENT_TICKET: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.selection_event_ticket);

/// Note a keyboard navigation action over a listing: an arrow, Home/End/PageUp/PageDown or a
/// type-ahead character typed into a supported listing (see `key_input::key_hook_proc`).
///
/// The run's own rather than a window's: it is one hand, and the cold-pin road asks which hand moved
/// last whichever process holds the keyboard hook (see `the_last_action_is_the_keyboard`).
pub(crate) fn note_a_keyboard_navigation_action() {
    let n = INPUT_ACTION_TICKET.fetch_add(1, Ordering::Relaxed) + 1;
    LAST_KEYBOARD_ACTION.store(n, Ordering::Release);
}

/// Note a mouse action: an unclaimed wheel notch, a press on a window that is not ours, or a
/// pointer move past the keyboard tolerance (see `wheel_input::wheel_hook_proc`).
pub(crate) fn note_a_mouse_action() {
    let n = INPUT_ACTION_TICKET.fetch_add(1, Ordering::Relaxed) + 1;
    LAST_MOUSE_ACTION.store(n, Ordering::Release);
}

/// The ticket of the last keyboard navigation action (see `note_a_keyboard_navigation_action`).
pub(crate) fn last_keyboard_action() -> u64 {
    LAST_KEYBOARD_ACTION.load(Ordering::Acquire)
}

/// The ticket of the last mouse action (see `note_a_mouse_action`).
pub(crate) fn last_mouse_action() -> u64 {
    LAST_MOUSE_ACTION.load(Ordering::Acquire)
}

/// Note a selection or focus change a listing reported after applying input: Explorer's view
/// raises this once its selection has moved to the item the key or click named, so a tick that
/// reads the selection on it sees the landed file (see `explorer_hook::selection_events`).
pub(crate) fn note_a_listing_selection_event() {
    SELECTION_EVENT_TICKET.fetch_add(1, Ordering::Release);
}

/// The ticket of the last selection or focus change a listing reported (see
/// `note_a_listing_selection_event`).
pub(crate) fn selection_event_ticket() -> u64 {
    SELECTION_EVENT_TICKET.load(Ordering::Acquire)
}

/// Whether the keyboard moved after the mouse, from the two tickets: `kb > mouse`. Both `0` is a
/// run that has seen neither action, and it is the mouse's screen by default.
pub(crate) fn the_last_action_is_the_keyboard(kb: u64, mouse: u64) -> bool {
    kb > mouse
}

/// Whether the last action the run saw was the keyboard's (see `the_last_action_is_the_keyboard`).
pub(crate) fn keyboard_was_the_last_action() -> bool {
    the_last_action_is_the_keyboard(last_keyboard_action(), last_mouse_action())
}

/// Pin-key presses since this was last called (see `PIN_PRESSES`).
pub(crate) fn take_presses() -> u32 {
    PIN_PRESSES.swap(0, Ordering::AcqRel)
}

/// The number of the last pin-key press counted (see `PIN_PRESS_SEQ`).
pub(crate) fn pin_press_seq() -> u64 {
    PIN_PRESS_SEQ.load(Ordering::Acquire)
}

/// The last press the Explorer hook answered with the pointer's file (see `PIN_PRESS_ANSWERED_SEQ`).
pub(crate) fn pin_press_answered_seq() -> u64 {
    PIN_PRESS_ANSWERED_SEQ.load(Ordering::Acquire)
}

/// Note that the Explorer hook has answered the press numbered `seq` with the pointer's file (see
/// `PIN_PRESS_ANSWERED_SEQ`).
pub(crate) fn note_pin_press_answered(seq: u64) {
    PIN_PRESS_ANSWERED_SEQ.store(seq, Ordering::Release);
}

/// Put `count` drained pin-key presses back on the serving block's count (see `take_presses` and
/// `PIN_PRESSES`): the preview loop took the press before the Explorer hook had answered it with a file,
/// so it gives the count back and takes it again on the tick the hook's answer wakes (see
/// `PIN_PRESS_SEQ`).
pub(crate) fn requeue_presses(count: u32) {
    PIN_PRESSES.fetch_add(count, Ordering::AcqRel);
}

/// Whether a pin-key press has been counted and the viewer has not drained it yet (see
/// `PIN_PRESSES`).
///
/// The hook reads this beside `a_cold_pin_promotion_is_owed`: a press counted between two
/// viewer ticks has not raised its synthetic hover or published the owed promotion either, so
/// it is a press the viewer still has to answer rather than one the hook may hide over.
pub(crate) fn a_pin_press_is_undrained() -> bool {
    PIN_PRESSES.load(Ordering::Acquire) != 0
}

/// Preview-shortcut presses counted and not yet consumed (see `TOGGLE_PRESSES`).
///
/// The drain that sends one tray message per press bounds its pass by this count and claims
/// each press one at a time (see `claim_one_preview_toggle_press`): taking the whole count
/// first lost every press whose send found the tray ring full.
pub(crate) fn preview_toggle_presses_pending() -> u32 {
    TOGGLE_PRESSES.load(Ordering::Acquire)
}

/// Claim one counted preview-shortcut press, answering whether there was one to claim.
///
/// The claim is the atomic decrement the old whole-count swap made, one press at a time: a
/// second preview loop standing (a detached window's) cannot claim the same press, so it
/// cannot send its message twice. The drain sends for a claimed press and puts it back
/// (`requeue_one_preview_toggle_press`) where the send was not carried, so a press is spent
/// only once it is on its way to the tray and a failed send leaves it for the next tick.
pub(crate) fn claim_one_preview_toggle_press() -> bool {
    TOGGLE_PRESSES
        .fetch_update(Ordering::AcqRel, Ordering::Acquire, |pending| {
            (pending != 0).then_some(pending - 1)
        })
        .is_ok()
}

/// Put one claimed preview-shortcut press back (see `claim_one_preview_toggle_press`).
pub(crate) fn requeue_one_preview_toggle_press() {
    TOGGLE_PRESSES.fetch_add(1, Ordering::AcqRel);
}

/// The pin key's main keys that are held, as a bit per chord slot.
///
/// It is what the preview side reads as "the hand is still on the press that took this pin up": the
/// activation Explorer dispatches for a middle press lands after this app's raise as often as before it,
/// so the band a raise gives back is held for the hand rather than for a duration (see
/// `pin_lifecycle::A_PRESS_BAND_IS_HELD_FOR`). The run's rather than a window's, because a hand is one
/// hand and the hook that counts an edge reads it back twice a message (see `the_pin_key_is_down`).
pub(crate) static PIN_MAIN_DOWN: RunFact<AtomicU32> = RunFact::of(|facts| &facts.pin_main_down);

/// Whether a key of the pin's own is down right now — a mouse button it is bound to included (see
/// `PIN_MAIN_DOWN`).
pub(crate) fn the_pin_key_is_down() -> bool {
    PIN_MAIN_DOWN.load(Ordering::Acquire) != 0
}

/// Whether a preview is made where a **browse dialog** is showing (`Preview Settings → General → Enable
/// in Browse Dialogs`), published for every road that may take no lock.
///
/// **The class of a window is not this question.** `window_classes::file_dialog_class_matches` answers
/// whether a frame is a `#32770` file dialog on facts of the desktop alone, because the low-level hooks
/// call it and a callback may wait on nothing; whether a preview is *made* there is the setting, and
/// the setting is asked where a preview is decided (see `a_listing_is_previewed`, and through it
/// `window_state::the_front_is_a_listing`, `focus_items::is_explorer_window` and
/// `file_dialog::dialog_item_path`).
///
/// A dialog is never Explorer's own window (see `explorer_class_matches`), so this silences nothing a
/// folder view answers for: with it off, a dialog reads as the window it was before a dialog was a
/// listing at all, which is exactly what the app did before the feature.
pub(crate) static BROWSE_DIALOG_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.browse_dialog_previews);

/// Tell every road that may take no lock whether a browse dialog is a listing the app answers for (see
/// `BROWSE_DIALOG_PREVIEWS`).
pub(crate) fn publish_browse_dialog_previews(enabled: bool) {
    BROWSE_DIALOG_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether a browse dialog is a listing the app answers for, as it was last published (see
/// `BROWSE_DIALOG_PREVIEWS`).
pub(crate) fn browse_dialog_previews() -> bool {
    BROWSE_DIALOG_PREVIEWS.load(Ordering::Acquire)
}

/// Whether a window is one a file is previewed in: Explorer's own folder window, or a browse dialog
/// while the setting says those are listings too (see `BROWSE_DIALOG_PREVIEWS`) — or voidtools
/// Everything's result window while that setting says the same of it.
///
/// It is the three class predicates with the settings read beside two of them, and it is a function here
/// rather than in `window_classes` because that module is the class alone: it is asked from a low-level
/// callback, and a setting is the one thing there cannot be asked there. Each kind of frame is gated by
/// its own published fact, so one switch thrown off never silences another kind.
/// Whether a window is one a file is previewed in: Explorer's own folder window, or a browse dialog
/// while the setting says those are listings too (see `BROWSE_DIALOG_PREVIEWS`) — or voidtools
/// Everything's result window while that setting says the same of it — or a Q-Dir pane while its own
/// switch is on (see `Q_DIR_PREVIEWS`).
///
/// It is the class predicates with the settings read beside the switchable ones, and it is a function here
/// rather than in `window_classes` because that module is the class alone: it is asked from a low-level
/// callback, and a setting is the one thing there cannot be asked there. Each kind of frame is gated by
/// its own published fact, so one switch thrown off never silences another kind. The desktop is the one
/// listing whose class is not a frame class of Explorer's: its icons are drawn in the desktop's own
/// `SHELLDLL_DefView`/`SysListView32`, and it is recognised by `desktop_listing_matches` (its `SHELLDLL_DefView`/`SysListView32` tree with the icons showing).
pub(crate) fn a_listing_is_previewed(hwnd: HWND) -> bool {
    crate::shell::window_classes::explorer_class_matches(hwnd)
        || a_dialog_is_previewed(hwnd)
        || an_everything_is_previewed(hwnd)
        || a_q_dir_is_previewed(hwnd)
        || an_arke_is_previewed(hwnd)
        || a_rustyfiles_is_previewed(hwnd)
        || a_gpui_app_is_previewed(hwnd)
        || crate::shell::window_classes::desktop_listing_matches(hwnd)
}

/// Whether `hwnd` is a browse dialog the app previews in right now — the dialog half of
/// `a_listing_is_previewed`, for the places that mean "this window is a dialog" rather than "this
/// window is a listing" (see `shell_views::item_window_of` and `focus_items::FocusedItemInfo::item_window`).
pub(crate) fn a_dialog_is_previewed(hwnd: HWND) -> bool {
    browse_dialog_previews() && crate::shell::window_classes::file_dialog_class_matches(hwnd)
}

/// Whether a preview is made where **voidtools Everything** is showing its results (`Preview Settings →
/// General → Enable in Everything`), published for every road that may take no lock.
///
/// **The class of a window is not this question**, for the reason `BROWSE_DIALOG_PREVIEWS` gives:
/// `window_classes::everything_class_matches` answers on facts of the desktop alone, because the
/// low-level hooks call it and a callback may wait on nothing, and whether a preview is made there is
/// the setting — asked where a preview is decided (see `a_listing_is_previewed` and
/// `an_everything_is_previewed`).
///
/// Everything's frame is never Explorer's own (see `explorer_class_matches`), so this silences nothing
/// a folder view answers for: off, Everything reads as the window it was before its list was a listing,
/// which is exactly what the app did before the feature.
pub(crate) static EVERYTHING_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.everything_previews);

/// Tell every road that may take no lock whether Everything's result window is a listing the app
/// answers for (see `EVERYTHING_PREVIEWS`).
pub(crate) fn publish_everything_previews(enabled: bool) {
    EVERYTHING_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether Everything's result window is a listing the app answers for, as it was last published (see
/// `EVERYTHING_PREVIEWS`).
pub(crate) fn everything_previews() -> bool {
    EVERYTHING_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is Everything's result window, and one the app previews in right now — the Everything
/// half of `a_listing_is_previewed`, for the places that mean "this is Everything" rather than "this is
/// a listing" (see `explorer_hook::everything`, which is the only road that may read that window).
pub(crate) fn an_everything_is_previewed(hwnd: HWND) -> bool {
    everything_previews() && crate::shell::window_classes::everything_class_matches(hwnd)
}

/// When the run last saw a hover, preview or pin event, in milliseconds on the machine's monotonic
/// tick count — the clock `Engine → Away Timer` counts from, kept in the run's own facts because the
/// event and the engine kept warm for it may be in two processes (see `app::afk`).
pub(crate) static LAST_ACTIVITY_TICK_MS: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_activity_tick_ms);

/// Whether a document's own viewer window (`RhpPdfViewer`) is up anywhere in the run.
///
/// **The run's rather than a window's, because the two askers live in two processes.** The
/// window is the viewer's (the engine runs there) and the predicate that reads it —
/// `pdf_viewer::a_documents_window` — is asked by the tray's key hook and Explorer hook as well
/// as by the viewer's own wheel hook. A process-local flag would answer no in the tray for a
/// document the viewer has on screen, and the tray's hooks would then count and swallow keys
/// inside a document's search box (see `a_documents_window`). It is one atomic word, so the
/// question stays one load for a hook that may take no lock.
pub(crate) static A_DOCUMENT_VIEWER_IS_UP: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.document_viewer_up);

/// Publish whether a document's viewer window is up anywhere in the run (see
/// `A_DOCUMENT_VIEWER_IS_UP`).
pub(crate) fn publish_a_document_viewer_is_up(up: bool) {
    A_DOCUMENT_VIEWER_IS_UP.store(up, Ordering::Release);
}

/// Whether a document's viewer window is up anywhere in the run (see `A_DOCUMENT_VIEWER_IS_UP`).
pub(crate) fn a_document_viewer_is_up() -> bool {
    A_DOCUMENT_VIEWER_IS_UP.load(Ordering::Acquire)
}

/// Whether any viewer of the run may have a player process standing — one `VIDEO_PID` names or
/// one a relaunch has parked. The Explorer hook's stray-player sweep is sent only while this is
/// true, so a desktop that never played anything pays one atomic load a tick rather than a
/// message to the viewer every second (see `explorer_hook::main_loop`).
pub(crate) static A_PLAYER_MAY_BE_RUNNING: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.player_may_be_running);

/// Publish whether any viewer may have a player process standing (see `A_PLAYER_MAY_BE_RUNNING`).
pub(crate) fn publish_a_player_may_be_running(may: bool) {
    A_PLAYER_MAY_BE_RUNNING.store(may, Ordering::Release);
}

/// Whether any viewer may have a player process standing (see `A_PLAYER_MAY_BE_RUNNING`).
pub(crate) fn a_player_may_be_running() -> bool {
    A_PLAYER_MAY_BE_RUNNING.load(Ordering::Acquire)
}

/// Whether a preview is made where **Q-Dir** is showing its panes (`Preview Settings → General → Enable
/// in Q-Dir`), published for every road that may take no lock.
///
/// **The class of a window is not this question**, for the reason `BROWSE_DIALOG_PREVIEWS` gives:
/// `window_classes::q_dir_class_matches` answers on facts of the desktop alone, because the low-level
/// hooks call it and a callback may wait on nothing, and whether a preview is made there is the setting.
///
/// Q-Dir's frame is never Explorer's own (see `explorer_class_matches`), so this silences nothing a folder
/// view answers for.
pub(crate) static Q_DIR_PREVIEWS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.q_dir_previews);

/// Tell every road that may take no lock whether a Q-Dir pane is a listing the app answers for (see
/// `Q_DIR_PREVIEWS`).
pub(crate) fn publish_q_dir_previews(enabled: bool) {
    Q_DIR_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether a Q-Dir pane is a listing the app answers for, as it was last published (see
/// `Q_DIR_PREVIEWS`).
pub(crate) fn q_dir_previews() -> bool {
    Q_DIR_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is Q-Dir's frame, and one the app previews in right now — the Q-Dir half of
/// `a_listing_is_previewed` (see `explorer_hook::q_dir`, which is the only road that may read its panes).
pub(crate) fn a_q_dir_is_previewed(hwnd: HWND) -> bool {
    q_dir_previews() && crate::shell::window_classes::q_dir_class_matches(hwnd)
}

/// Whether a preview is made where **rustyfiles** is showing a folder (`Preview Settings → General →
/// Enable in rustyfiles`), published for every road that may take no lock.
///
/// **The window class is not this question**, because rustyfiles draws in a stock GPUI window class
/// shared with the Zed editor and every other GPUI program: the class is what tells a GPUI window from
/// another program's, and the process image (`rustyfiles.exe`) is what tells rustyfiles from the rest of
/// them. The process lookup is one `OpenProcess` and one `QueryFullProcessImageNameW` into this
/// function's own stack buffer, no lock and no allocation, so a low-level hook may ask it; off, a
/// rustyfiles window is the window it was before the feature (see `RUSTYFILES_PREVIEWS`).
pub(crate) static RUSTYFILES_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.rustyfiles_previews);

/// Tell every road that may take no lock whether a rustyfiles window is a listing the app answers for
/// (see `RUSTYFILES_PREVIEWS`).
pub(crate) fn publish_rustyfiles_previews(enabled: bool) {
    RUSTYFILES_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether a rustyfiles window is a listing the app answers for, as it was last published (see
/// `RUSTYFILES_PREVIEWS`).
pub(crate) fn rustyfiles_previews() -> bool {
    RUSTYFILES_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is a rustyfiles window the app previews in right now: the GPUI window class and the
/// `rustyfiles.exe` process behind it (see `window_classes::gpui_class_matches` and
/// `window_classes::window_process_image_matches`).
pub(crate) fn a_rustyfiles_is_previewed(hwnd: HWND) -> bool {
    rustyfiles_previews()
        && crate::shell::window_classes::gpui_class_matches(hwnd)
        && crate::shell::window_classes::window_process_image_matches(hwnd, b"rustyfiles.exe")
}

/// Whether a preview is made where **Arke** is showing a folder (`Preview Settings → General → Enable in
/// Arke`), published for every road that may take no lock.
///
/// Arke's window class (`ArkeWindow`) is its own, so the class is the whole of the test and the setting
/// is read beside it; off, an Arke window is the window it was before the feature (see
/// `ARKE_PREVIEWS`).
pub(crate) static ARKE_PREVIEWS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.arke_previews);

/// Tell every road that may take no lock whether an Arke window is a listing the app answers for (see
/// `ARKE_PREVIEWS`).
pub(crate) fn publish_arke_previews(enabled: bool) {
    ARKE_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether an Arke window is a listing the app answers for, as it was last published (see
/// `ARKE_PREVIEWS`).
pub(crate) fn arke_previews() -> bool {
    ARKE_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is an Arke frame the app previews in right now (see `window_classes::arke_class_matches`).
pub(crate) fn an_arke_is_previewed(hwnd: HWND) -> bool {
    arke_previews() && crate::shell::window_classes::arke_class_matches(hwnd)
}

/// Whether a preview is made in **any other GPUI application** (`Preview Settings → General → Enable in
/// GPUI App`), published for every road that may take no lock.
///
/// **The GPUI window class is shared by every GPUI program**, so this switch is the one that says the
/// generic path reader is tried in a window that is not rustyfiles's: on, a GPUI window whose process is
/// not `rustyfiles.exe` is a listing the generic reader is pointed at, and a window that names no path
/// answers nothing. Off where the app starts (see `GPUI_APP_PREVIEWS`).
pub(crate) static GPUI_APP_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.gpui_app_previews);

/// Tell every road that may take no lock whether any other GPUI window is a listing the app answers for
/// (see `GPUI_APP_PREVIEWS`).
pub(crate) fn publish_gpui_app_previews(enabled: bool) {
    GPUI_APP_PREVIEWS.store(enabled, Ordering::Release);
}

/// Whether any other GPUI window is a listing the app answers for, as it was last published (see
/// `GPUI_APP_PREVIEWS`).
pub(crate) fn gpui_app_previews() -> bool {
    GPUI_APP_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is a GPUI window the app previews in right now through the generic reader: the GPUI
/// window class and a process that is not `rustyfiles.exe` (see `window_classes::gpui_class_matches`).
pub(crate) fn a_gpui_app_is_previewed(hwnd: HWND) -> bool {
    gpui_app_previews()
        && crate::shell::window_classes::gpui_class_matches(hwnd)
        && !crate::shell::window_classes::window_process_image_matches(hwnd, b"rustyfiles.exe")
}

/// The keys a standing pin answers, as the commands they mean.
///
/// The table is here because the two sides have to agree about it and neither owns it: the hook reads it
/// to know which keys are the pin's before it may swallow one — `TranslateMessage` runs after every
/// low-level hook has returned, so a swallowed key never becomes a character — and the pin's own window
/// procedure reads it to answer the keys that reach it (see
/// `preview_window::pinned_key_message_command`). A key listed on one side and not the other is a key one
/// of them acts on and the other one throws away.
pub(crate) const PIN_KEY_COMMANDS: [(i32, u8); 13] = [
    (0x25, 0),  // VK_LEFT   -> Previous
    (0x27, 1),  // VK_RIGHT  -> Next
    (0x1B, 2),  // VK_ESCAPE -> Close
    (0x20, 3),  // VK_SPACE  -> TogglePlayback
    (0x54, 4),  // VK_T      -> NextSubtitle
    (0x26, 5),  // VK_UP     -> CaretUp
    (0x21, 6),  // VK_PRIOR  -> PageBack
    (0x28, 7),  // VK_DOWN   -> CaretDown
    (0x22, 8),  // VK_NEXT   -> PageOn
    (0x24, 9),  // VK_HOME   -> PageTop
    (0x23, 10), // VK_END    -> PageBottom
    (0x72, 11), // VK_F3     -> FindNext
    (0x0D, 12), // VK_RETURN -> PlayRow
];

/// The command number the pin key's own press is counted under when it is `Space` — the one key the
/// table above also binds to a pin command of its own.
///
/// It is not a row of `PIN_KEY_COMMANDS`: that table maps one key to one command, and `Space` is
/// both the pin key and, for a media pin, the play/pause. The hook decides at the press whether the
/// key it saw matched a pin-key chord as well (see `key_input::key_hook_proc`), and counts the
/// press under this number instead so the loop answers it as the pin key's own (see
/// `PinCommand::PinKey`).
pub(crate) const PIN_COMMAND_PIN_KEY: u8 = 13;

/// How many commands `PIN_KEY_COMMANDS` names, which is how many counters are kept for them.
///
/// Named rather than written as the `13` of an array length so that a command added to the table above is
/// a command this count has to be told about, rather than one whose presses are counted into a counter
/// that was never reserved for it. One more than the table holds, because the pin key's own
/// `Space` press is counted beside it (see `PIN_COMMAND_PIN_KEY`).
pub(crate) const PIN_COMMAND_COUNT: usize = 14;

/// How many Win chords the pin answers, which is how many counters are kept for them: the pin's own
/// minimize, and its window carried to the display on either side, in that order (see
/// `take_pin_win_chords` and `key_input::pin_win_chord`).
pub(crate) const PIN_WIN_CHORD_COUNT: usize = 3;

/// Which command of `PIN_KEY_COMMANDS` a virtual key is listed under, or `None` for a key this app does
/// not answer.
pub(crate) fn pin_key_command(vk: i32) -> Option<u8> {
    PIN_KEY_COMMANDS
        .iter()
        .find(|(key, _)| *key == vk)
        .map(|(_, command)| *command)
}

/// Whether a message about a key a standing pin answers is one the pin's own window would act on.
///
/// The class of the message is part of the question rather than an accident of which arm of a window
/// procedure it arrived on: a pinned window answers a key pressed plainly and answers no chord at all
/// (`WM_SYSKEYDOWN` is swallowed there so that `Alt+F4` cannot close it and `Alt+Tab` cannot leave it),
/// so **the hook must not count a system key either**. It did, and the difference was a chord acted on for
/// a caret this app is in: `Ctrl`+Left walked the pin's folder and `Ctrl`+Space held its film, each of them
/// for a chord the pin's own window had just thrown away.
pub(crate) fn pin_key_message_acts(message: u32) -> bool {
    message == windows::Win32::UI::WindowsAndMessaging::WM_KEYDOWN
}

/// Whether a window belongs to a viewer this tray started: the hover's window, the window a pin stands
/// in, the host a film is drawn in, a bubble or the menu it carries, a taskbar stand-in, a page's source.
///
/// **It is a question about the process the window was made in**, not a list of the windows we made: a
/// list would be published by the side that makes windows, and that side makes many of them, so a list is
/// a leak every time one is made. The process a window belongs to is the one thing about it that does not
/// change as the preview side changes what it draws, and the registry below is the tray's own record of
/// which process that is — the viewer it began, or itself where it draws its own previews.
///
/// **A run has more than one of them once a pin has been detached.** The window that left is still a
/// window of this app's standing over the desktop, so it is recorded beside the one the hovers are drawn
/// in (see `DETACHED_VIEWER_PIDS`), and a press on it is judged the way it was judged before the pin
/// became its own.
///
/// It is asked of a press the hook reads, so that a click on a pinned window is read out of the listing
/// that window is standing on rather than taken as a click on something that is not a listing at all (see
/// `click_is_over_a_listing`).
pub(crate) fn window_is_a_viewers(window: isize) -> bool {
    if window == 0 {
        return false;
    }

    let mut pid = 0u32;
    // Safety: asks the window's own thread for the process it was made in; nothing is dereferenced.
    unsafe {
        GetWindowThreadProcessId(HWND(window as *mut core::ffi::c_void), Some(&mut pid));
    }

    pid != 0 && (pid == the_viewer_process() || is_a_window_of_its_own(pid))
}

/// The process this run's previews are drawn in, or `0` where none is recorded.
///
/// It is the viewer the tray began. **Nothing recorded is this process's own**, which is what the call this
/// replaced answered: a run that draws its own previews has no second process to name, and that is every
/// fallback run and every test.
///
/// Written before the threads that ask are begun, and only again when a viewer that died is begun in its
/// place; read on every press the hook reads, which is why it is one atomic and not a lock.
static THE_VIEWER: AtomicU32 = AtomicU32::new(0);

/// Note the process this run's previews are drawn in (see `THE_VIEWER`).
pub(crate) fn note_the_viewer_process(pid: u32) {
    THE_VIEWER.store(pid, Ordering::Release);
}

/// How many windows of this run's own may be standing beside the one the hovers are drawn in.
///
/// A fixed number of slots rather than a list that grows, because the reader takes no lock: the question
/// is asked of a press on the hook's own path, and a lock that reader waited on would be a hook that stops
/// answering Explorer behind a preview thread (`THE_VIEWER` is an atomic for the same reason).
///
/// shortcut: a run that detaches more windows than this stops recognising the oldest of them, which reads
/// a press on that window as a press on a window that is not this app's rather than as a press over the
/// listing it stands on; upgrade to a set that grows if a user ever meets it.
const DETACHED_VIEWERS: usize = 16;

/// The processes of this run that are windows of their own: every viewer whose pin was detached, and
/// which draws its own window and nothing else from then on (see `window_is_a_viewers` and `app::detach`).
static DETACHED_VIEWER_PIDS: [AtomicU32; DETACHED_VIEWERS] =
    [const { AtomicU32::new(0) }; DETACHED_VIEWERS];

/// Which slot the next window of this run's own is written in: the record is a ring, and the oldest of a
/// run that detaches more windows than there are slots is the one that is lost.
static NEXT_DETACHED_VIEWER: AtomicUsize = AtomicUsize::new(0);

/// Note a window of this run's own, standing beside the one the hovers are drawn in (see
/// `DETACHED_VIEWER_PIDS`).
pub(crate) fn note_a_detached_viewer(pid: u32) {
    if pid == 0 {
        return;
    }

    let at = NEXT_DETACHED_VIEWER.fetch_add(1, Ordering::Relaxed) % DETACHED_VIEWERS;
    DETACHED_VIEWER_PIDS[at].store(pid, Ordering::Release);
}

#[cfg(test)]
pub(crate) fn clear_detached_viewer_for_test(pid: u32) {
    for slot in &DETACHED_VIEWER_PIDS {
        let _ = slot.compare_exchange(pid, 0, Ordering::AcqRel, Ordering::Acquire);
    }
}

/// Whether the process this run's previews are drawn in has become a window of its own: the viewer the
/// hovers are served by has left, and one is owed (see `app::detach` and `app::viewer`).
pub(crate) fn the_viewer_has_left() -> bool {
    let noted = THE_VIEWER.load(Ordering::Acquire);
    noted != 0 && is_a_window_of_its_own(noted)
}

/// Whether `pid` is a process of this run that has a window of its own standing (see
/// `DETACHED_VIEWER_PIDS`).
fn is_a_window_of_its_own(pid: u32) -> bool {
    DETACHED_VIEWER_PIDS
        .iter()
        .any(|slot| slot.load(Ordering::Acquire) == pid)
}

/// Current live-config publication generation.
pub(crate) fn config_generation() -> u64 {
    the_run_facts().config_generation.load(Ordering::Acquire)
}

/// Bump live-config publication generation and return the new value.
pub(crate) fn bump_config_generation() -> u64 {
    the_run_facts()
        .config_generation
        .fetch_add(1, Ordering::AcqRel)
        .wrapping_add(1)
}

/// Signal all viewers (serving + detached) to tear down gracefully and wake their preview loops.
pub(crate) fn request_shutdown() {
    the_run_facts()
        .shutdown_requested
        .store(true, Ordering::Release);
    wake_preview_loop();
    wake_config_watcher();
    // Safety: an event of this run's own, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(preview_shutdown_event());
    }
}

/// Whether the tray has requested graceful shutdown.
pub(crate) fn shutdown_requested() -> bool {
    the_run_facts().shutdown_requested.load(Ordering::Acquire)
}

/// Whether any viewer slot belongs to a live process other than `exclude_pid`.
pub(crate) fn any_live_viewer_other_than(exclude_pid: u32) -> bool {
    the_run_facts()
        .has_live_viewer_excluding(&[exclude_pid], crate::app::engine_processes::is_running)
}

/// Whether any detached viewer process of this run is still alive (checks both the detached PID ring
/// and claimed seam blocks outside the tray and current serving viewer).
pub(crate) fn has_active_detached_viewer_with(is_alive: impl Fn(u32) -> bool) -> bool {
    let any_recorded = DETACHED_VIEWER_PIDS.iter().any(|slot| {
        let pid = slot.load(Ordering::Acquire);
        pid != 0 && is_alive(pid)
    });
    if any_recorded {
        return true;
    }

    let tray_pid = std::process::id();
    let serving_pid = THE_VIEWER.load(Ordering::Acquire);
    the_run_facts().has_live_viewer_excluding(&[tray_pid, serving_pid], is_alive)
}

fn the_viewer_process() -> u32 {
    let noted = THE_VIEWER.load(Ordering::Acquire);
    if noted != 0 {
        return noted;
    }

    // Safety: asks the kernel for this process's own id; nothing is dereferenced.
    unsafe { GetCurrentProcessId() }
}

// What the two sides ask each other for by name, in one doorway rather than across the modules that
// happen to define them. A symbol here is a crossing: the tray side calls the preview side through this
// list, and the preview side calls the tray side through the rest of this module. What makes the step
// after this one a change of one module is that every one of these is named from here, so a body that
// becomes a message, a published fact or a round trip has no call site to follow it.
pub(crate) use crate::shell::explorer_hook::{view_sort_of, SortKey, ViewSort};
pub(crate) use crate::shell::tray::FONT_SIZE_CHOICES;
pub(crate) use crate::ui::preview_window::{
    hide_preview, monitor_dpi_from_point, note_engine_page_drag, pin_press_was_not_a_pick,
    pointer_item_box, pointer_item_holds, press_pinned_preview, preview_pointer_hold,
    publish_pin_media_press, publish_pointer_item_box, refresh_pin, refresh_preview,
    refresh_preview_types, refresh_render_html, request_pin_end, request_pin_menu_dismiss,
    show_preview, show_preview_keyboard, take_pin_handed_off, take_pin_menu_pressed,
    take_pin_resumed, trim_subtitle_cache, update_pinned_preview,
};

/// The press, click and run-input facts of a test binary are one process-wide copy, so the tests
/// that write them take turns rather than reading each other's writes (see `the_input_facts`).
#[cfg(test)]
pub(crate) static THE_INPUT_FACTS: Mutex<()> = Mutex::new(());

/// **The one section a test binary can make is named for this process** (see `a_section_of_this_run`),
/// so the two tests that make one take turns rather than resetting the other's facts under it.
#[cfg(test)]
pub(crate) static THE_ONE_SECTION: Mutex<()> = Mutex::new(());

#[cfg(test)]
mod tests {
    use super::*;
    use std::process::Stdio;
    use std::time::{Duration, Instant};
    use windows::Win32::Foundation::WAIT_OBJECT_0;

    fn the_one_section() -> std::sync::MutexGuard<'static, ()> {
        THE_ONE_SECTION
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    /// The press and click facts of the run are one process-wide copy in a test binary, so the
    /// tests that write them take turns rather than reading each other's writes.
    fn the_input_facts() -> std::sync::MutexGuard<'static, ()> {
        THE_INPUT_FACTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    /// The variable that makes a run of the transport test the second process rather than the first, and
    /// the pid of the run it draws for in it.
    const THE_SECOND_PROCESS: &str = "RHP_SEAM_SECOND_PROCESS";

    /// Which of a tray's two viewers a run of the block test is: the two stand at once, and each publishes
    /// numbers of its own (see `two_viewers_stand_in_blocks_of_their_own`).
    const WHICH_VIEWER: &str = "RHP_SEAM_BLOCK";

    /// How long the first process waits on anything the second one owes it.
    const AN_ANSWER: Duration = Duration::from_secs(5);

    /// How long the second process's own waits are given: the bound a wake that never came sits out, and
    /// the whole of what a broken seam can cost this test.
    const A_WAKE: u32 = 2000;

    /// How long the first process paces before it signals, so that the wait it is signalling is one that is
    /// already armed: a wake answered before that wait exists proves the ring, not the wake. The second
    /// process arms it within microseconds of publishing the fact above, and the whole test is kept short —
    /// the window tests beside it are the suite's own flake and a long block here is what tips them over.
    const AN_ARMED_WAIT: Duration = Duration::from_millis(30);

    /// How often the first process looks at a fact the second one publishes.
    const A_LOOK: Duration = Duration::from_millis(1);

    /// Every preview message a slot carries, with something in every field of each.
    fn carried_preview_messages() -> Vec<PreviewMessage> {
        let path = PathBuf::from("listing/film.mkv");

        vec![
            PreviewMessage::Show(path.clone(), 10, 20, Some(AvoidRegion::text((1, 2, 3, 4)))),
            PreviewMessage::Show(
                path.clone(),
                10,
                20,
                Some(AvoidRegion::column((-1, -2, -3, -4))),
            ),
            PreviewMessage::Show(path.clone(), 10, 20, None),
            PreviewMessage::ShowKeyboard(path.clone(), 1, 2, 3, 4, Some((5, 6, 7, 8)), true),
            PreviewMessage::ShowKeyboard(path.clone(), 1, 2, 3, 4, None, false),
            PreviewMessage::Hide,
            PreviewMessage::Refresh,
            PreviewMessage::RefreshTypes,
            PreviewMessage::StopEngines,
            PreviewMessage::HideHtmlPage,
            PreviewMessage::TrimCaches,
            PreviewMessage::KillStrayPlayer,
            PreviewMessage::Pin {
                path: path.clone(),
                rect: (9, 10, 11, 12),
                arriving: true,
            },
            PreviewMessage::PinCold { path: path.clone() },
            PreviewMessage::PinBox((13, 14, 15, 16)),
            PreviewMessage::PinUpdate(path.clone()),
            PreviewMessage::PinPress { window: 4242 },
            PreviewMessage::PinNoPick { window: -4242 },
            PreviewMessage::PinChanged,
            PreviewMessage::TrayVolume { audio: true },
            PreviewMessage::TrayTextSize { percent: 175 },
            PreviewMessage::ConfigChanged,
            PreviewMessage::ForgetVideoGeometry,
            PreviewMessage::KeepExtraction {
                path: Some(path.clone()),
            },
            PreviewMessage::KeepExtraction { path: None },
            PreviewMessage::OfficeRenderReady {
                path: path.clone(),
                generation: 7,
                ok: false,
            },
            PreviewMessage::VideoProbed {
                path: path.clone(),
                generation: 8,
            },
            PreviewMessage::MeasureProbed {
                path: path.clone(),
                size: Some((1920, 1080)),
            },
            PreviewMessage::MeasureProbed {
                path: path.clone(),
                size: None,
            },
            PreviewMessage::VideoSubtitlesReady(path.clone()),
            PreviewMessage::MagickReady {
                path: path.clone(),
                generation: 9,
                ok: true,
            },
            PreviewMessage::PeazipReady {
                path: path.clone(),
                generation: 10,
                ok: true,
            },
            PreviewMessage::PinRestore,
        ]
    }

    /// What a second process of this binary said, both streams: what it held is a panic, and the harness
    /// prints that to its own output rather than to the one a panic would have gone to.
    fn what_it_said(ended: &std::process::Output) -> String {
        format!(
            "{}{}",
            String::from_utf8_lossy(&ended.stdout),
            String::from_utf8_lossy(&ended.stderr)
        )
    }

    /// A message through a slot and back is the message it went in as, compared as a slot again: what a
    /// conversion drops shows up here as a difference rather than as a preview drawn from less.
    fn a_preview_round_trip(message: PreviewMessage) {
        let carried = SeamMessage::of_preview(&message).expect("a message that fits a slot");
        let back = carried.as_preview().expect("a message back");
        assert_eq!(SeamMessage::of_preview(&back), Some(carried));
    }

    #[test]
    fn every_carried_preview_message_survives_a_slot() {
        for message in carried_preview_messages() {
            a_preview_round_trip(message);
        }
    }

    #[test]
    fn every_tray_message_survives_a_slot() {
        for message in [
            TrayMessage::TogglePinAlwaysOnTop,
            TrayMessage::TogglePreviewEnabled,
            TrayMessage::PinClick("pin: the press named no file".to_owned()),
            TrayMessage::ViewerDetached(4242),
        ] {
            let carried = SeamMessage::of_tray(&message).expect("a notice that fits a slot");
            let back = carried.as_tray().expect("a notice back");
            assert_eq!(SeamMessage::of_tray(&back), Some(carried));
        }
    }

    #[test]
    fn a_region_and_the_column_it_is_come_back_as_they_went() {
        let message = PreviewMessage::Show(
            PathBuf::from("listing/note.txt"),
            10,
            20,
            Some(AvoidRegion::column((1, 2, 3, 4))),
        );
        let back = SeamMessage::of_preview(&message)
            .expect("a message that fits a slot")
            .as_preview()
            .expect("a message back");

        let PreviewMessage::Show(path, x, y, Some(region)) = back else {
            panic!("a preview of a hovered file, which came with a region");
        };
        assert_eq!(path, PathBuf::from("listing/note.txt"));
        assert_eq!((x, y), (10, 20));
        assert_eq!(region.region, (1, 2, 3, 4));
        assert!(region.column);
    }

    #[test]
    fn a_path_that_does_not_fit_a_slot_is_a_message_that_is_not_carried() {
        let long = PathBuf::from("a".repeat(SEAM_TEXT_UNITS + 1));

        assert!(SeamMessage::of_preview(&PreviewMessage::PinUpdate(long)).is_none());
    }

    /// **A block with no pin up never shadows the standing pin's box or buttons.** Only the block
    /// whose `PIN_UP` is set answers the pin's geometry (see `the_pin_block`): a dead viewer's block
    /// still holding its last box and button boxes — the stale rectangle that refused every click
    /// inside it after a detached window closed — is asked for nothing while a live pin stands.
    #[test]
    fn a_stale_block_never_shadows_the_live_pins_box_or_buttons() {
        let stale = (100, 100, 300, 200);
        let live = (500, 500, 700, 600);

        with_a_stale_block_and_a_live_pin(stale, live, || {
            assert_eq!(
                preview_window_rect(),
                Some(live),
                "the standing pin's block is the box, not the dead block ahead of it"
            );
            assert!(
                !pin_button_covers((stale.0 + 1, stale.1 + 1)),
                "and the dead block's stale button boxes are no standing pin's buttons"
            );
            assert_eq!(
                the_bubble_window(),
                0x2B0B,
                "the live pin's bubble window is preferred to the dead block's"
            );
            assert_eq!(the_menu_window(), 0x2A0A, "and so is its menu window");

            // The live block's own button still answers for the live pin.
            the_run_facts().viewers[1].pin_buttons[0].store(
                pack_a_box(Some((live.0, live.1, live.0 + 20, live.1 + 20))),
                Ordering::Release,
            );
            assert!(pin_button_covers((live.0 + 1, live.1 + 1)));
            assert!(!pin_button_covers((stale.0 + 1, stale.1 + 1)));
        });
    }

    /// **A crashed viewer's pin block no longer keeps the pin gate up or answers presses.** A viewer
    /// that dies with a pin standing leaves its block claimed with `pin_up` set and the last box,
    /// buttons, windows, key owner and hover facts it published — no code ran in the dead process to
    /// withdraw them. Read as facts of the run, that pin held every hover back and refused every pin
    /// press for the rest of the session; only the blocks of live processes answer, so the next hover
    /// is previewed again and a new pin can be taken up, and the crashed viewer's block is reclaimable
    /// by a replacement viewer.
    #[test]
    fn a_crashed_viewers_pin_block_no_longer_holds_the_pin_gate_or_answers_presses() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _the_section_is_mine = the_one_section();
        let _input = the_input_facts();
        let facts = the_run_facts();

        // A real process that has ended, so the liveness answer is the machine's own.
        let mut short_lived = crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        .arg("--exact")
        .arg("no_test_of_that_name")
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .expect("a process that exits at once");
        let crashed = short_lived.id();
        let _ = short_lived.wait();
        assert!(
            !crate::app::engine_processes::is_running(crashed),
            "the viewer process is gone"
        );

        let saved = std::array::from_fn(|at| BlockSnapshot::of(facts, at));
        let _put_back = TwoBlocksPutBack { saved };
        let previous_viewer = THE_VIEWER.swap(crashed, Ordering::AcqRel);
        let _viewer_put_back = ViewerPutBack(previous_viewer);

        // This process's own block is alive and at rest.
        let own = &facts.viewers[0];
        own.owner.store(std::process::id(), Ordering::Release);
        own.pin_up.store(false, Ordering::Release);
        own.pin_window_box.store(NO_REGION, Ordering::Release);
        own.pin_buttons[0].store(NO_REGION, Ordering::Release);
        own.pin_bubble_hwnd.store(0, Ordering::Release);
        own.pin_menu_hwnd.store(0, Ordering::Release);
        own.pin_keys_owner.store(0, Ordering::Release);
        own.pin_keys_video.store(0, Ordering::Release);
        own.preview_hover.store(0, Ordering::Release);

        // The crashed viewer's block still says a pin stands, with the last window, button, key and
        // hover facts it published.
        let dead = &facts.viewers[1];
        let stale_box = pack_a_box(Some((100, 100, 300, 200)));
        dead.owner.store(crashed, Ordering::Release);
        dead.pin_up.store(true, Ordering::Release);
        dead.pin_window_box.store(stale_box, Ordering::Release);
        dead.pin_buttons[0].store(stale_box, Ordering::Release);
        dead.pin_bubble_hwnd.store(0x1B0B, Ordering::Release);
        dead.pin_menu_hwnd.store(0x1A0A, Ordering::Release);
        dead.pin_keys_owner.store(0xAB00, Ordering::Release);
        dead.pin_keys_video.store(0xAB01, Ordering::Release);
        dead.preview_hover.store(1, Ordering::Release);

        assert!(
            !the_pin_is_up(),
            "a pin published by a dead viewer is no pin standing"
        );
        assert_eq!(
            preview_window_rect(),
            None,
            "and its last box is no pin's box"
        );
        assert!(
            !pin_button_covers((150, 150)),
            "nor are its last buttons the pin's buttons"
        );
        assert_eq!(the_bubble_window(), 0, "nor is its bubble the pin's bubble");
        assert_eq!(the_menu_window(), 0, "nor its menu the pin's menu");
        assert_eq!(
            PIN_KEYS_OWNER.load(Ordering::Acquire),
            0,
            "the serving facts fall back to the live block, not the dead viewer's key owner"
        );
        assert!(
            !cursor_preview_hover().any(),
            "and the dead viewer's last hover is not the run's hover"
        );
        assert!(
            facts.a_block_can_be_had(),
            "the crashed viewer's block can be claimed by a replacement viewer"
        );
    }

    /// Put the process-local viewer pid back when a test that names one is done.
    struct ViewerPutBack(u32);

    impl Drop for ViewerPutBack {
        fn drop(&mut self) {
            note_the_viewer_process(self.0);
        }
    }

    /// **Releasing a viewer's block leaves nothing of the viewer's pin behind.** The block goes
    /// back to the pool with `owner = 0` and every published fact at rest, so a viewer begun after
    /// it claims the block again and nothing reads the stale box, key owner or windows.
    #[test]
    fn releasing_a_viewers_block_clears_its_owner_and_pin_facts() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _input = THE_INPUT_FACTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let _the_section_is_mine = the_one_section();
        let facts = the_run_facts();
        let previous_own = THE_OWN_BLOCK.swap(0, Ordering::AcqRel);
        let block = &facts.viewers[0];
        block.reset();
        block.owner.store(std::process::id(), Ordering::Release);
        block.pin_up.store(true, Ordering::Release);
        block
            .pin_window_box
            .store(pack_a_box(Some((1, 2, 3, 4))), Ordering::Release);
        block
            .pin_zoom_region
            .store(pack_a_box(Some((5, 6, 7, 8))), Ordering::Release);
        block
            .models_band
            .store(pack_a_box(Some((9, 10, 11, 12))), Ordering::Release);
        block
            .pin_playlist_band
            .store(pack_a_box(Some((13, 14, 15, 16))), Ordering::Release);
        block.pin_buttons[0].store(pack_a_box(Some((17, 18, 19, 20))), Ordering::Release);
        block.pin_buttons[1].store(pack_a_box(Some((21, 22, 23, 24))), Ordering::Release);
        block.pin_keys_owner.store(0xABC0, Ordering::Release);
        block.pin_keys_topmost.store(true, Ordering::Release);
        block.pin_follows_the_listing.store(true, Ordering::Release);
        block.pin_bubble_hwnd.store(0xB0B, Ordering::Release);
        block.pin_menu_hwnd.store(0xE0E, Ordering::Release);

        release_this_block();

        assert_eq!(
            block.owner.load(Ordering::Acquire),
            0,
            "the slot is free again"
        );
        assert!(
            !block.pin_up.load(Ordering::Acquire),
            "and no pin of the released block is up"
        );
        assert_eq!(block.pin_window_box.load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_zoom_region.load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.models_band.load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_playlist_band.load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_buttons[0].load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_buttons[1].load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_keys_owner.load(Ordering::Acquire), 0);
        assert!(!block.pin_keys_topmost.load(Ordering::Acquire));
        assert!(!block.pin_follows_the_listing.load(Ordering::Acquire));
        assert_eq!(block.pin_bubble_hwnd.load(Ordering::Acquire), 0);
        assert_eq!(block.pin_menu_hwnd.load(Ordering::Acquire), 0);

        block.reset();
        THE_OWN_BLOCK.store(previous_own, Ordering::Release);
    }

    /// **The wheel hook's gate tracks published wheel regions, and a released block clears
    /// its bit.** Publishing any wheel region sets the run's one-bit-per-block mask, withdrawing
    /// it clears the bit, and a viewer that exits through `release_this_block` cannot leave
    /// the gate stuck on.
    #[test]
    fn the_wheel_gate_follows_published_regions_and_clears_on_release() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _input = THE_INPUT_FACTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let _the_section_is_mine = the_one_section();
        let facts = the_run_facts();
        let previous_own = THE_OWN_BLOCK.swap(0, Ordering::AcqRel);
        let block = &facts.viewers[0];
        block.reset();
        block.owner.store(std::process::id(), Ordering::Release);

        // Other frames may still be published from a prior test, so clear the wheel
        // regions first and establish the off state explicitly.
        for region in [
            &PIN_VOLUME_REGION,
            &PIN_FPS_REGION,
            &TEXT_SCROLL_REGION,
            &TEXT_SIZE_REGION,
            &PIN_ZOOM_REGION,
            &MODELS_BAND,
            &PIN_PLAYLIST_BAND,
        ] {
            region.publish(None);
        }
        assert!(
            !a_wheel_region_is_published(),
            "no published wheel region leaves the gate off"
        );

        PIN_ZOOM_REGION.publish(Some((10, 20, 300, 400)));
        assert!(
            a_wheel_region_is_published(),
            "a pinned picture's zoom box turns the gate on"
        );
        PIN_ZOOM_REGION.publish(None);
        assert!(
            !a_wheel_region_is_published(),
            "withdrawing the last wheel box turns it off"
        );

        TEXT_SCROLL_REGION.publish(Some((10, 20, 300, 400)));
        assert!(
            a_wheel_region_is_published(),
            "a text scroll box turns it on as well"
        );
        release_this_block();
        assert!(
            !a_wheel_region_is_published(),
            "a released viewer block clears its bit and cannot stick the gate on"
        );

        block.reset();
        THE_OWN_BLOCK.store(previous_own, Ordering::Release);
    }

    /// **The facts of a pin are its own block's, and a name is published whole or not at all.**
    ///
    /// A name published by a block with no pin up is no pin's file, and a file in flight there is no
    /// pin's file in flight: a window that left the ring mid-load holds both, and reading either as the
    /// pin's is every pick of that file refused in silence (see `the_pin_block` and
    /// `pin_is_on_its_way_to`). The facts are this process's own copy in a test (see `LOCAL_FACTS`), so
    /// what is written here is read back here — and put at rest at the end, since the copy is one for the
    /// whole binary.
    #[test]
    fn the_facts_of_a_pin_are_its_own_blocks_and_a_name_is_whole_or_nothing() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _the_section_is_mine = the_one_section();
        let facts = the_run_facts();
        let path = Path::new("listing/a note.txt");
        let other = Path::new("listing/on its way.png");
        let at_rest = |block: &'static ViewerFacts| {
            block.pin_up.store(false, Ordering::Release);
            block.pin_file_in_flight.store(0, Ordering::Release);
            block.pin_path_len.store(0, Ordering::Release);
        };

        facts.viewers[0]
            .owner
            .store(std::process::id(), Ordering::Release);
        facts.viewers[1].owner.store(4_242, Ordering::Release);
        at_rest(&facts.viewers[0]);
        at_rest(&facts.viewers[1]);
        publish_the_pinned_path(None);
        assert_eq!(pinned_path(), None);

        publish_the_pinned_path(Some(path));
        assert_eq!(
            pinned_path(),
            None,
            "a name published by a block with no pin up is no pin's file"
        );

        PIN_UP.store(true, Ordering::Release);
        assert_eq!(
            pinned_path().as_deref(),
            Some(path),
            "and the pin's own block is the one that names the pin's file"
        );

        // A name longer than the facts can hold is no name rather than half of one.
        let long = PathBuf::from("a".repeat(SEAM_PIN_PATH_UNITS + 1));
        publish_the_pinned_path(Some(long.as_path()));
        assert_eq!(pinned_path(), None);

        // **A window that left the ring mid-load**: a block standing of its own with a file in flight and
        // no pin up. The file it names is no pin's, and a pick of it is not dropped on its account.
        facts.viewers[1]
            .pin_file_in_flight
            .store(fingerprint_of(other), Ordering::Release);
        assert!(
            !pin_is_on_its_way_to(other),
            "a file in flight in a block with no pin is no pin's file in flight"
        );

        // The pin's own block is the one asked, and its own flag is the one that answers.
        facts.viewers[0]
            .pin_file_in_flight
            .store(fingerprint_of(other), Ordering::Release);
        assert!(
            pin_is_on_its_way_to(other),
            "the pin's own flag is the one the update road is refused by"
        );

        // And a pin up with nothing in flight answers nothing: a flag is not a file on its way.
        facts.viewers[0]
            .pin_file_in_flight
            .store(0, Ordering::Release);
        assert!(!pin_is_on_its_way_to(other));

        publish_the_pinned_path(None);
        at_rest(&facts.viewers[0]);
        at_rest(&facts.viewers[1]);
        facts.viewers[0].owner.store(0, Ordering::Release);
        facts.viewers[1].owner.store(0, Ordering::Release);
    }

    /// **A reader of the pinned path reuses the name it decoded until the seam republishes it.**
    /// The hook asks every pinned tick; without the write-count check every ask rebuilt the
    /// `PathBuf` and decoded the UTF-16 buffer again. Changing the buffer without advancing the
    /// write count must stay invisible, and a real publish (including an empty one) must be read.
    #[test]
    fn the_pinned_path_reader_reuses_a_name_until_the_seam_republishes_it() {
        let facts = ViewerFacts::new();
        let path_a = Path::new("listing/a note.txt");
        let path_b = Path::new("listing/another note.png");
        let mut reader = PinnedPathReader::default();

        write_pin_path_into(&facts, path_a);
        reader.refresh_from(Some(&facts));
        assert_eq!(reader.current(), Some(path_a));

        // A change to the buffer that bumped no write count is not a publish.
        facts.pin_path[0].store(u32::from('z'), Ordering::Relaxed);
        reader.refresh_from(Some(&facts));
        assert_eq!(
            reader.current(),
            Some(path_a),
            "an unchanged write generation answers from the cached name"
        );

        write_pin_path_into(&facts, path_b);
        reader.refresh_from(Some(&facts));
        assert_eq!(reader.current(), Some(path_b));

        write_pin_path_into(&facts, Path::new(""));
        reader.refresh_from(Some(&facts));
        assert_eq!(
            reader.current(),
            None,
            "a republished empty path clears the cached name"
        );

        write_pin_path_into(&facts, path_a);
        reader.refresh_from(Some(&facts));
        assert_eq!(reader.current(), Some(path_a));
        reader.refresh_from(None);
        assert_eq!(reader.current(), None, "no pin block means no pinned path");
    }

    /// **The file under the pointer is taken, not read** (see `take_the_pointer_file`): a press that has
    /// already been answered is not one to answer again, and a second tick holding the same name is the same
    /// press pinning the same file twice.
    #[test]
    fn the_file_under_the_pointer_is_taken_once() {
        let path = Path::new("listing/a file under the hand.png");

        publish_the_pointer_file(None);
        assert_eq!(
            take_the_pointer_file(),
            None,
            "nothing under the pointer is nothing"
        );

        publish_the_pointer_file(Some(path));
        assert_eq!(
            take_the_pointer_file().as_deref(),
            Some(path),
            "the hook's own answer is the file the press names"
        );
        assert_eq!(
            take_the_pointer_file(),
            None,
            "once: a stale name can never be pinned twice"
        );
    }

    #[test]
    fn the_ask_to_go_behind_reaches_every_viewer_and_is_taken_once() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _the_section_is_mine = the_one_section();
        let facts = the_run_facts();
        let stood_in = facts.blocks(&facts.viewers[0], false);

        ask_the_pin_to_go_behind_in(stood_in, 0x1234);
        assert!(
            stood_in
                .iter()
                .flatten()
                .all(|block| PIN_BEHIND_ASK.in_block(block).load(Ordering::Acquire) == 0x1234),
            "the window the user came back to is written into every window of the run's"
        );

        assert_eq!(
            take_the_pin_behind_ask(),
            Some(0x1234),
            "and the pin's own viewer takes it"
        );
        assert_eq!(
            take_the_pin_behind_ask(),
            None,
            "once: a second tick has nothing to lower"
        );
    }

    #[test]
    fn a_viewer_that_is_named_is_the_process_a_window_is_judged_by() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        note_the_viewer_process(4242);
        assert_eq!(the_viewer_process(), 4242);
        assert!(!window_is_a_viewers(0), "no window belongs to anybody");

        // And back to nothing recorded, which is this process's own previews and what every other test
        // in this binary reads.
        note_the_viewer_process(0);
        assert_eq!(the_viewer_process(), std::process::id());
    }

    #[test]
    fn a_ring_keeps_its_order_and_drops_what_it_cannot_hold() {
        let ring = SeamRing::new();
        assert_eq!(ring.pop(), None);

        for press in 0..SEAM_RING_SLOTS as i64 {
            assert!(ring.push(SeamMessage::of(SeamMessage::HIDE, &[press]), "test"));
        }
        assert!(
            !ring.push(SeamMessage::of(SeamMessage::HIDE, &[]), "test"),
            "a full ring keeps nothing"
        );

        for press in 0..SEAM_RING_SLOTS as i64 {
            let message = ring.pop().expect("a message that was pushed");
            assert_eq!(message.numbers[0], press);
        }
        assert_eq!(ring.pop(), None);
    }

    #[test]
    fn a_section_carries_the_facts_and_a_ring_of_the_messages() {
        let _the_section_is_mine = the_one_section();

        // Mapped and not published: every other test in this binary reads and writes the facts as it finds
        // them, and moving them under it is not this test's to do.
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section every run can open");
        };
        // Safety: a view of this run's own section, written with the at-rest facts and told to nobody.
        let facts = unsafe { &*facts };

        assert!(
            !facts.viewers[0].pin_up.load(Ordering::Acquire),
            "a section starts at rest"
        );
        assert_eq!(
            facts.viewers[0].pin_zoom_region.load(Ordering::Acquire),
            NO_REGION,
            "a box that was never published is no box, not the one at the origin"
        );

        // The ring is the one part of the section nothing else here touches, and a message through it is
        // the mapped bytes being written and read again.
        assert!(facts
            .preview_ring
            .push(SeamMessage::of(SeamMessage::HIDE, &[7]), "test"));
        assert_eq!(
            facts.preview_ring.pop().map(|message| message.numbers[0]),
            Some(7)
        );
    }

    /// The pin's own walk is answered on the channel of the process that asked, and it can be answered on
    /// nothing else: a step names a playlist and the spawner behind it, and a fixed slot holds neither. Put
    /// through the rings instead, every **Next**/**Previous** press would answer nothing — the arc would
    /// turn out `PIN_JOB_GIVEUP` and the pin would never be shown the file it stepped onto (see
    /// `send_preview` and `next_preview_message`).
    #[test]
    fn the_pin_planners_answer_has_a_road_a_slot_does_not() {
        // It sends through the process's own channel and wakes this run's preview event, which are the two
        // things every other test in this binary that sends a preview also touches: taking the section's
        // turn is what keeps it from sharing a sender with one of them (see `the_one_section`).
        let _the_section_is_mine = the_one_section();

        let answer = PreviewMessage::PinAnswered(PinPlanned::OpenWith {
            path: PathBuf::from("listing/a note.txt"),
            name: "Notepad".to_string(),
        });

        // A slot cannot carry it, which is the whole of why it must not be offered to the ring.
        assert!(
            SeamMessage::of_preview(&answer).is_none(),
            "the pin's answer is not a slot's to carry"
        );

        // And the channel is, on the road a loop reads it by.
        let (tx, rx) = std::sync::mpsc::channel();
        let previous = PREVIEW_SENDER
            .lock()
            .ok()
            .and_then(|mut held| held.replace(tx));
        send_preview_here(answer);
        if let Ok(mut held) = PREVIEW_SENDER.lock() {
            *held = previous;
        }

        let Some(PreviewMessage::PinAnswered(PinPlanned::OpenWith { path, name })) =
            rx.try_recv().ok()
        else {
            panic!("the answer a process made is one that process can read");
        };
        assert_eq!(path, PathBuf::from("listing/a note.txt"), "the name, whole");
        assert_eq!(name, "Notepad", "and the answer it carried");
    }

    /// **A press the tray's hook answers is a press the process holding the pin hears**, which `pinned()`
    /// cannot answer from the tray: the copy it reads is written by the process that installed the pin, and
    /// in a run of two processes that is never this one. Asked of that copy alone, every press answered in
    /// a listing was answered with nothing — no band held across the listing's own activation, and no pin
    /// put back behind the window the press was made in (see `press_pinned_preview` and
    /// `pin_press_was_not_a_pick`).
    #[test]
    fn a_press_in_the_listing_reaches_a_pin_the_other_process_is_holding() {
        // It replaces the process's own preview sender and publishes a pin-up fact that the whole binary
        // reads: the section's turn is what keeps it from doing both under another test (see
        // `the_one_section`).
        let _the_section_is_mine = the_one_section();

        let (tx, rx) = std::sync::mpsc::channel();
        let previous = PREVIEW_SENDER
            .lock()
            .ok()
            .and_then(|mut held| held.replace(tx));

        // The published fact and nothing else: a pin is up for the run, and the copy this process draws
        // by is untouched, which is the state the tray is in.
        let was_up = PIN_UP.load(Ordering::Acquire);
        PIN_UP.store(true, Ordering::Release);
        assert!(the_pin_is_up(), "a pin the run publishes is a pin up");

        crate::ui::preview_window::press_pinned_preview(7);
        crate::ui::preview_window::pin_press_was_not_a_pick(9);

        PIN_UP.store(was_up, Ordering::Release);
        if let Ok(mut held) = PREVIEW_SENDER.lock() {
            *held = previous;
        }

        let Some(PreviewMessage::PinPress { window }) = rx.try_recv().ok() else {
            panic!("the pick's press is asked of the pin holding it");
        };
        assert_eq!(window, 7, "and it names the window the press was made in");

        let Some(PreviewMessage::PinNoPick { window }) = rx.try_recv().ok() else {
            panic!("and a press that named no file is asked of it too");
        };
        assert_eq!(window, 9, "naming the listing the pin is put behind");
    }

    #[test]
    fn every_block_a_run_has_is_claimed_once_and_the_last_one_is_none() {
        let _the_section_is_mine = the_one_section();
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section every run can open");
        };
        // Safety: a view of this run's own section, and the blocks it holds are this test's to claim.
        let facts = unsafe { &*facts };
        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
        }

        // One block a viewer, taken in the order they are free, and the pid is what one is asked by.
        let claimed: Vec<usize> = (1..=SEAM_VIEWERS as u32)
            .map(|pid| facts.claim_a_block(pid).expect("a free block of the run's"))
            .collect();
        assert_eq!(
            claimed.len(),
            SEAM_VIEWERS,
            "a block for every viewer it may have"
        );

        for pid in 1..=SEAM_VIEWERS as u32 {
            assert_eq!(
                facts.facts_of(pid).map(|block| block as *const ViewerFacts),
                Some(&facts.viewers[(pid - 1) as usize] as *const ViewerFacts),
                "the block a viewer stands in is the one its pid is asked by"
            );
        }

        // **A pool whose every block a running process holds answers none**, which is what a detach asks
        // before it flips anything (see `a_block_can_be_had`). The pids claimed above are not this process's
        // own, so whether any of them is still a process is the machine's answer rather than this test's.
        for block in facts.viewers.iter() {
            block.owner.store(std::process::id(), Ordering::Release);
        }
        assert_eq!(facts.claim_a_block(4242), None, "and none for one more");
        assert!(
            !facts.a_block_can_be_had(),
            "and no detach it would leave a viewer owing"
        );

        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
        }
    }

    /// **A block a viewer walked out of is one the next viewer walks into.** Nothing gives a block back when
    /// its viewer ends, so without the second pass of `claim_a_block` a run that lost viewers — a window
    /// detached and closed, a viewer that died — would spend its blocks and then draw nothing at all for the
    /// rest of its life, every viewer begun after that stopping at its own start-up.
    ///
    /// The child here is a viewer's own start and nothing else: it joins, takes a block and stops, which is
    /// the block a viewer that exits leaves behind. Every block of the run is then marked with that gone pid,
    /// as a run whose windows have all closed would leave them, and the viewers begun after are ones no free
    /// block is left for.
    #[test]
    fn a_run_keeps_beginning_viewers_past_the_blocks_it_has() {
        if let Some(tray) = std::env::var(THE_SECOND_PROCESS)
            .ok()
            .and_then(|pid| pid.parse().ok())
        {
            a_viewer_that_stops_once_it_has_a_block(tray);
            return;
        }

        let _the_section_is_mine = the_one_section();
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section a viewer can open");
        };
        // Safety: a view of this run's own section, and the blocks it holds are this test's to mark.
        let facts = unsafe { &*facts };
        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
        }

        // The tray's own block, claimed as a run's tray claims it at its start-up.
        assert_eq!(
            facts.claim_a_block(std::process::id()),
            Some(0),
            "the tray stands in the first block of its own"
        );

        let (first, gone) = a_viewer_stops_after_its_block();
        assert_eq!(
            first, 1,
            "a viewer takes the first block the tray's leaves free"
        );
        assert!(
            !crate::app::engine_processes::is_running(gone),
            "the viewer that took it has gone"
        );
        assert_eq!(
            facts.viewers[first].owner.load(Ordering::Acquire),
            gone,
            "and its pid is still what the block says: no block is ever given back"
        );

        // Every block the run has left marked by that gone pid, a run whose windows all closed.
        for block in facts.viewers.iter().skip(1) {
            block.owner.store(gone, Ordering::Release);
        }
        assert!(facts.a_block_can_be_had(), "a block is had again");

        let (second, second_pid) = a_viewer_stops_after_its_block();
        assert_ne!(second, 0, "a viewer stands in a block the gone one held");
        assert_eq!(
            facts.viewers[second].owner.load(Ordering::Acquire),
            second_pid,
            "and the block is the one it claimed rather one it was refused"
        );

        // And the one after it: a run keeps beginning viewers against the blocks it has, not against the
        // number of viewers it has begun.
        let (third, third_pid) = a_viewer_stops_after_its_block();
        assert_ne!(third, 0, "a run keeps beginning viewers past them");
        assert_eq!(
            facts.viewers[third].owner.load(Ordering::Acquire),
            third_pid,
            "and the block is the one it claimed"
        );

        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
        }
    }

    /// Begin a viewer of this run and answer the block it stood in and its pid: the process stops as soon as
    /// it has claimed one, so the block it took is the one a viewer that has gone leaves behind (see
    /// `a_run_keeps_beginning_viewers_past_the_blocks_it_has`).
    fn a_viewer_stops_after_its_block() -> (usize, u32) {
        let child = crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        .arg(stringify!(
            a_run_keeps_beginning_viewers_past_the_blocks_it_has
        ))
        // The block index said on the child's own stdout rather than through a fact of the section: the
        // process is gone by the time this side reads it, and what a harness captures is given up by it.
        .arg("--nocapture")
        .env(THE_SECOND_PROCESS, std::process::id().to_string())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("a second process of this test binary");
        let pid = child.id();

        let ended = child.wait_with_output().expect("the second process ended");
        let said = what_it_said(&ended);
        assert!(ended.status.success(), "the second process held: {said}");

        let at = said
            .split_whitespace()
            .skip_while(|word| *word != "block")
            .nth(1)
            .and_then(|at| at.parse().ok())
            .unwrap_or_else(|| panic!("the block it stood in was said: {said}"));
        assert_ne!(at, NO_BLOCK, "the second process claimed a block: {said}");

        (at, pid)
    }

    /// The second process: a viewer's own start and then nothing — a viewer that stops the moment it has a
    /// block, which is what leaves a block a pid that has gone still holds (see `claim_a_block`).
    fn a_viewer_that_stops_once_it_has_a_block(tray: u32) {
        let joined = join_the_seam_section(tray);
        assert!(joined, "the section the tray opened is joined");
        let at = the_block_it_stands_in().unwrap_or(NO_BLOCK);
        println!("joined 1 block {at}");
    }

    /// The place in the section's `viewers` of the block this process stands in, or nothing where it stands
    /// in none (see `THE_OWN_BLOCK`).
    fn the_block_it_stands_in() -> Option<usize> {
        let own = the_facts() as *const ViewerFacts;
        the_run_facts()
            .viewers
            .iter()
            .position(|block| std::ptr::eq(block, own))
    }

    #[test]
    fn a_ring_wraps_onto_its_first_slots() {
        let ring = SeamRing::new();

        for press in 0..(SEAM_RING_SLOTS as i64 * 3) {
            assert!(ring.push(SeamMessage::of(SeamMessage::HIDE, &[press]), "test"));
            let message = ring.pop().expect("the message just pushed");
            assert_eq!(message.numbers[0], press);
        }
    }

    /// **The seam over a real process boundary, which is the one road no other test here takes.**
    ///
    /// Every other test reads the facts from this process's own copy (see `LOCAL_FACTS`), and that is
    /// exactly why a run of two processes could lose every preview with the suite green: the section, the
    /// three events named for the tray's pid and the ring the hovers cross on are all of them a second
    /// process's business, and nothing here had ever been a second process. So this test is two. The first
    /// opens the section and the events and waits; the second — this same test binary, begun again with
    /// `THE_SECOND_PROCESS` set — joins them through the very calls a viewer makes at its own start (see
    /// `join_the_seam_section`), and answers.
    ///
    /// What it proves, each in the direction the app uses it: a fact the tray publishes is read by the
    /// viewer; a hover the tray pushes is popped by the viewer with its path and its numbers whole; the wake
    /// the tray signals ends a wait in the viewer that was already armed; and the same two in reverse — a
    /// fact and a notice the viewer publishes are read by the tray.
    #[test]
    fn a_viewer_of_another_process_draws_from_the_section_the_tray_opened() {
        if let Some(tray) = std::env::var(THE_SECOND_PROCESS)
            .ok()
            .and_then(|pid| pid.parse().ok())
        {
            a_viewer_answers(tray);
            return;
        }

        let _the_section_is_mine = the_one_section();
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section a viewer can open");
        };

        // **The run's three names are opened before the second process exists**, events included: a named
        // event lives while a handle to it does, so a viewer that signalled one and exited before this side
        // had ever asked for it would leave the tray creating a fresh object nothing was ever signalled on,
        // and the wake this test is about would be waited out to the bound instead (see
        // `preview_channel_event` and `tray_channel_event`).
        let _ = preview_channel_event();
        let _ = tray_channel_event();

        // Safety: a view of this run's own section, freshly written with the at-rest facts and told to the
        // second process by its name alone; nothing else in this process writes it.
        let facts = unsafe { &*facts };

        let child = crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        // The name of this test rather than a harness flag of its own: the second process runs this same
        // test, and `THE_SECOND_PROCESS` is what makes it the second process (see above).
        .arg(stringify!(
            a_viewer_of_another_process_draws_from_the_section_the_tray_opened
        ))
        .env(THE_SECOND_PROCESS, std::process::id().to_string())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("a second process of this test binary");

        // The second process says it is up by publishing a fact rather than by making an event of its own:
        // it is the first thing it does once it has joined, and the fact this wait is looking at. The
        // block it publishes in is the one its pid is asked by (see `facts_of`).
        let deadline = Instant::now() + AN_ANSWER;
        let mut standing = None;
        while standing.is_none() && Instant::now() < deadline {
            standing = facts.facts_of(child.id());
            std::thread::sleep(A_LOOK);
        }
        let Some(block) = standing else {
            let said = what_it_said(&child.wait_with_output().expect("the second process ended"));
            panic!("the second process stands in a block of its own: {said}");
        };

        let deadline = Instant::now() + AN_ANSWER;
        while block.preview_under_pointer.load(Ordering::Acquire) == 0 && Instant::now() < deadline
        {
            std::thread::sleep(A_LOOK);
        }
        let it_said_it_was_up = block.preview_under_pointer.load(Ordering::Acquire) != 0;

        // A fact the tray publishes, and the hover it pushes at the same point the hook's road does.
        block.pin_zoom_delta.store(7, Ordering::Release);
        let hover = PreviewMessage::Show(
            PathBuf::from("listing/a note.txt"),
            10,
            20,
            Some(AvoidRegion::column((1, 2, 3, 4))),
        );
        assert!(
            facts.preview_ring.push(
                SeamMessage::of_preview(&hover).expect("a hover that fits a slot"),
                "test"
            ),
            "the preview ring has room for one hover"
        );
        std::thread::sleep(AN_ARMED_WAIT);
        // Safety: an event of this run's own, signalled: nothing here is dereferenced. The wake the tray's
        // own `send_preview` sends, on the same event.
        unsafe {
            let _ = SetEvent(preview_channel_event());
        }

        // Safety: an event of this run's own, waited on for a bound: nothing here is dereferenced.
        let woken =
            unsafe { WaitForSingleObject(tray_channel_event(), AN_ANSWER.as_millis() as u32) };
        let notice = facts.tray_ring.pop().and_then(|slot| slot.as_tray());
        let the_fact = block.text_scroll_delta.load(Ordering::Acquire);

        let ended = child.wait_with_output().expect("the second process ended");
        let said = what_it_said(&ended);

        assert!(it_said_it_was_up, "the section is joined: {said}");
        assert!(ended.status.success(), "the second process held: {said}");
        assert_eq!(
            woken, WAIT_OBJECT_0,
            "the notice it pushed woke this wait: {said}"
        );
        assert!(
            matches!(notice, Some(TrayMessage::PinClick(..))),
            "and it is the notice it pushed: {said}"
        );
        assert_eq!(the_fact, -3, "a fact it published is read here: {said}");
    }

    /// **A window of its own is woken on an event of its own.** The run's preview event is the
    /// serving viewer's, and a detached window that waited on it would reset a wake meant for the
    /// hovers (see `wait_preview_channel`); what it waits on instead is the event named for its own
    /// pid, which is also what lets the tray wake it by name (see `wake_the_viewer_of`).
    #[test]
    fn a_detached_window_is_woken_on_an_event_of_its_own() {
        struct DetachedNoLonger;
        impl Drop for DetachedNoLonger {
            fn drop(&mut self) {
                crate::app::detach::forget_this_window_is_its_own();
            }
        }

        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let wake = this_viewers_wake_event();
        assert!(
            !wake.0.is_null(),
            "this process has a wake event of its own to be waited on"
        );
        // Safety: an event of this process's own, reset and waited on for nothing; nothing here is
        // dereferenced.
        unsafe {
            let _ = ResetEvent(wake);
        }

        let _detached = DetachedNoLonger;
        crate::app::detach::this_window_is_its_own();
        wake_preview_loop();

        // Safety: an event of this process's own, asked whether the wake reached it; nothing here is
        // dereferenced.
        assert_eq!(
            unsafe { WaitForSingleObject(wake, 0) },
            WAIT_OBJECT_0,
            "the wake a detached window is sent lands on its own event"
        );
    }

    /// The second process: a viewer's own start, and then the answers a viewer owes the tray.
    fn a_viewer_answers(tray: u32) {
        assert!(
            join_the_seam_section(tray),
            "the section the tray opened is joined rather than made"
        );
        let facts = the_facts();
        assert_eq!(
            facts.owner.load(Ordering::Acquire),
            std::process::id(),
            "and it stands in a block of its own, asked of by its pid"
        );
        // It is up: a fact, because a fact is the one thing both processes read without an event of their
        // own (see the wait above). Nothing here waits for the tray's signal until this is written.
        facts.preview_under_pointer.store(1, Ordering::Release);

        // Safety: an event of this run's own, named for the tray's pid, waited on for a bound: nothing
        // here is dereferenced.
        assert_eq!(
            unsafe { WaitForSingleObject(preview_channel_event(), A_WAKE) },
            WAIT_OBJECT_0,
            "the wait the tray's wake had to reach ends on that signal rather than on the bound"
        );

        // **A wake is not the tray's until the ring says so.** The event is the run's, and this is a
        // process of a test binary in which every other test that sends a preview signals the same one:
        // a wake this process did not earn is one a viewer waits out rather than reads as an empty ring
        // (see `wait_preview_channel`), and the wait above is what proves the signal reached — not what
        // proves which signal it was.
        let run = the_run_facts();
        let deadline = Instant::now() + AN_ANSWER;
        let mut popped = run.preview_ring.pop();
        while popped.is_none() && Instant::now() < deadline {
            std::thread::sleep(A_LOOK);
            popped = run.preview_ring.pop();
        }

        let Some(PreviewMessage::Show(path, x, y, Some(region))) =
            popped.and_then(|slot| slot.as_preview())
        else {
            panic!("the hover the tray pushed is in the ring");
        };
        assert_eq!(path, PathBuf::from("listing/a note.txt"), "the name, whole");
        assert_eq!((x, y), (10, 20), "and the point it was hovered at");
        assert_eq!(region.region, (1, 2, 3, 4), "and the box that came with it");
        assert!(region.column, "and that the box is a column of the view");
        assert_eq!(
            facts.pin_zoom_delta.load(Ordering::Acquire),
            7,
            "a fact the tray published is read here"
        );

        // And the other way: a fact the tray reads and a notice on the ring it drains.
        facts.text_scroll_delta.store(-3, Ordering::Release);
        assert!(
            run.tray_ring.push(
                SeamMessage::of_tray(&TrayMessage::PinClick("the second process".to_owned()))
                    .expect("a notice that fits a slot"),
                "test"
            ),
            "the tray ring has room for one notice"
        );
        // Safety: an event of this run's own, signalled: nothing here is dereferenced.
        unsafe {
            let _ = SetEvent(tray_channel_event());
        }
    }

    /// **Two viewers stand at once, and neither one's facts are the other's.**
    ///
    /// A run has two of them the moment a pin is detached: the viewer serving the hovers and the window
    /// that left the ring. Both used to publish into one record, so a notch turned over the detached pin
    /// was claimed by the hover's viewer, and the boxes a notch belongs to, the window under the pointer
    /// and the pin's own handles were whichever of the two wrote last. So this test is the tray with both
    /// of them standing: two processes of this same binary, each claiming a block of its own and
    /// publishing a number only its own block can hold, and the tray reading them by pid and writing what
    /// it owns for the run into every block a viewer stands in.
    #[test]
    fn two_viewers_stand_in_blocks_of_their_own() {
        if let Some(tray) = std::env::var(THE_SECOND_PROCESS)
            .ok()
            .and_then(|pid| pid.parse().ok())
        {
            let which = std::env::var(WHICH_VIEWER)
                .ok()
                .and_then(|which| which.parse().ok())
                .expect("a numbered viewer of the tray's two");
            two_viewers_answer(tray, which);
            return;
        }

        let _the_section_is_mine = the_one_section();
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section two viewers can open");
        };
        // Safety: a view of this run's own section, and the blocks it holds are this test's to claim.
        let facts = unsafe { &*facts };

        // One section is made for the whole binary, so it is put back at rest rather than read as the test
        // beside it left it: no block stood in and nothing of that test's published.
        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
            block.pin_zoom_delta.store(0, Ordering::Release);
            block.pin_bubble_hwnd.store(0, Ordering::Release);
            block.preview_under_pointer.store(0, Ordering::Release);
            block.pin_presses.store(0, Ordering::Release);
            block.pin_end_requested.store(false, Ordering::Release);
        }

        // The run stands in a block of its own before it begins one viewer, which is what gives the two
        // that follow two blocks of their own rather than one the tray is also in (see
        // `open_the_seam_section`).
        assert!(
            facts.claim_a_block(std::process::id()).is_some(),
            "a block for the run itself"
        );

        let first = a_viewer_of_block(1);
        let second = a_viewer_of_block(2);

        // Each says it is up by publishing a number rather than by an event of its own: what this wait is
        // looking at is the fact only a viewer standing in its own block could have written.
        let deadline = Instant::now() + AN_ANSWER;
        let (one, two) = loop {
            let published = |child: &std::process::Child| {
                facts
                    .facts_of(child.id())
                    .filter(|block| block.pin_zoom_delta.load(Ordering::Acquire) != 0)
            };
            if let (Some(one), Some(two)) = (published(&first), published(&second)) {
                break (one, two);
            }
            assert!(
                Instant::now() < deadline,
                "both viewers stand in blocks of their own"
            );
            std::thread::sleep(A_LOOK);
        };

        // **No crosstalk**: each block holds the number the viewer standing in it published, whole, and
        // nothing of the other's.
        assert_eq!(
            one.pin_zoom_delta.load(Ordering::Acquire),
            -7,
            "the first's own count"
        );
        assert_eq!(
            two.pin_zoom_delta.load(Ordering::Acquire),
            -14,
            "and the second's"
        );
        assert_eq!(
            one.pin_bubble_hwnd.load(Ordering::Acquire),
            0x1000,
            "the first's own bubble"
        );
        assert_eq!(
            two.pin_bubble_hwnd.load(Ordering::Acquire),
            0x2000,
            "and the second's"
        );

        // **Hover admission is the serving viewer's answer and nobody else's** — the question the wheel
        // asks of the block whose box the notch was turned in (see `the_pointer_is_on`).
        assert!(
            the_pointer_is_on(one),
            "the pointer stands on the serving viewer's preview"
        );
        assert!(
            !the_pointer_is_on(two),
            "and on nothing the window that left the ring drew"
        );

        // **What the run writes for its windows reaches every one of them**: a press of the pin key is
        // each window's to act on, and a pin asked to come down is the pin of whichever one holds it.
        let stood_in = facts.blocks(&facts.viewers[0], false);
        count_a_pin_press_in(stood_in);
        ask_the_pin_to_come_down_in(stood_in);
        for (block, which) in [(one, "the first"), (two, "the second")] {
            assert_eq!(
                block.pin_presses.load(Ordering::Acquire),
                1,
                "the press reaches {which}"
            );
            assert!(
                block.pin_end_requested.load(Ordering::Acquire),
                "and the ask for the pin does too, at {which}"
            );
        }

        for (child, which) in [(first, "the first"), (second, "the second")] {
            let ended = child.wait_with_output().expect("the viewer ended");
            let said = what_it_said(&ended);
            assert!(ended.status.success(), "{which} viewer held: {said}");
        }
    }

    /// One of the two viewers of the block test, as the same binary begun again.
    fn a_viewer_of_block(which: u8) -> std::process::Child {
        crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        .arg(stringify!(two_viewers_stand_in_blocks_of_their_own))
        .env(THE_SECOND_PROCESS, std::process::id().to_string())
        .env(WHICH_VIEWER, which.to_string())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("a viewer of this same test binary")
    }

    /// A viewer of the block test: its own block claimed, its own numbers published, and then the facts
    /// the tray wrote for every window standing read out of that same block.
    fn two_viewers_answer(tray: u32, which: u8) {
        assert!(
            join_the_seam_section(tray),
            "the section the tray opened is joined rather than made"
        );
        let facts = the_facts();
        assert_eq!(
            facts.owner.load(Ordering::Acquire),
            std::process::id(),
            "the block this viewer stands in is claimed for it, and asked of by its pid"
        );

        facts
            .pin_zoom_delta
            .store(-7 * i32::from(which), Ordering::Release);
        facts
            .pin_bubble_hwnd
            .store(0x1000 * isize::from(which), Ordering::Release);
        // The first of the two is the window the hovers are served from, which is what the tray's answer
        // about the thing under the pointer is made of; the second is the window that left the ring.
        facts
            .preview_under_pointer
            .store(u32::from(which == 1), Ordering::Release);

        let deadline = Instant::now() + Duration::from_millis(u64::from(A_WAKE));
        while !facts.pin_end_requested.load(Ordering::Acquire) {
            assert!(
                Instant::now() < deadline,
                "the ask the tray made for the pin reached this block"
            );
            std::thread::sleep(A_LOOK);
        }
        assert_eq!(
            facts.pin_presses.load(Ordering::Acquire),
            1,
            "and so did the press it counted for every window standing"
        );
    }

    #[test]
    fn reclaiming_dead_viewer_slot_zeroes_all_stale_fields() {
        let seam = SeamFacts::new();
        // Fill every slot with dead PIDs and dirty mutable fields.
        for (i, block) in seam.viewers.iter().enumerate() {
            let dead_pid = 10_000 + i as u32;
            block.owner.store(dead_pid, Ordering::Release);
            block.pin_up.store(true, Ordering::Relaxed);
            block.pin_path[0].store(u32::from(b'X'), Ordering::Relaxed);
            block.pin_path_len.store(1, Ordering::Relaxed);
            block.pin_path_writing.store(4, Ordering::Relaxed);
            block.engine_hwnd.store(0x1234, Ordering::Relaxed);
            block.engine_showing.store(true, Ordering::Relaxed);
            block.pin_buttons[0].store(42, Ordering::Relaxed);
            block.pin_presses.store(9, Ordering::Relaxed);
            block.pin_end_requested.store(true, Ordering::Relaxed);
        }

        // Reclaim slot 0 for a new viewer PID (all previous PIDs report dead).
        let slot = seam
            .claim_a_block_with(99_999, |_| false)
            .expect("dead slot must be reclaimed");
        let block = &seam.viewers[slot];

        assert_eq!(block.owner.load(Ordering::Acquire), 99_999);
        assert!(!block.pin_up.load(Ordering::Acquire));
        assert_eq!(block.pin_path_len.load(Ordering::Acquire), 0);
        assert_eq!(block.pin_path_writing.load(Ordering::Acquire), 0);
        assert_eq!(block.engine_hwnd.load(Ordering::Acquire), 0);
        assert!(!block.engine_showing.load(Ordering::Acquire));
        assert_eq!(block.pin_buttons[0].load(Ordering::Acquire), NO_REGION);
        assert_eq!(block.pin_presses.load(Ordering::Acquire), 0);
        assert!(!block.pin_end_requested.load(Ordering::Acquire));
    }

    #[test]
    fn seqlock_readers_retry_under_concurrent_writes() {
        use std::sync::Arc;

        let facts = Arc::new(ViewerFacts::new());
        let done = Arc::new(AtomicBool::new(false));
        let path_a = PathBuf::from(r"C:\folder\alpha_file_name.png");
        let path_b = PathBuf::from(r"C:\folder\beta_longer_file_name.mkv");
        write_pin_path_into(&facts, &path_a);

        // Concurrent write stress: no torn reads and high success rate under active updates.
        let w_facts = Arc::clone(&facts);
        let w_done = Arc::clone(&done);
        let w_a = path_a.clone();
        let w_b = path_b.clone();
        let writer = std::thread::spawn(move || {
            let mut flip = false;
            while !w_done.load(Ordering::Relaxed) {
                write_pin_path_into(&w_facts, if flip { &w_a } else { &w_b });
                flip = !flip;
                std::thread::sleep(Duration::from_micros(50));
            }
        });

        let mut successes = 0usize;
        for _ in 0..500 {
            if let Some(read) = a_pinned_path_of(&facts) {
                assert!(
                    read == path_a || read == path_b,
                    "torn seqlock read: {read:?}"
                );
                successes += 1;
            }
        }

        done.store(true, Ordering::Relaxed);
        let _ = writer.join();
        assert!(
            successes > 450,
            "expected retrying seqlock to succeed overwhelmingly, got {successes}/500"
        );
    }

    fn write_pin_path_into(facts: &ViewerFacts, path: &Path) {
        facts.pin_path_writing.fetch_add(1, Ordering::AcqRel);
        let mut len = 0;
        for unit in path.as_os_str().encode_wide() {
            facts.pin_path[len].store(u32::from(unit), Ordering::Relaxed);
            len += 1;
        }
        facts.pin_path_len.store(len as u32, Ordering::Release);
        facts.pin_path_writing.fetch_add(1, Ordering::Release);
    }

    #[test]
    fn seam_tracks_shutdown_flag_config_generation_and_live_detached_viewers() {
        let seam = SeamFacts::new();
        assert!(!seam.shutdown_requested.load(Ordering::Acquire));
        assert_eq!(seam.config_generation.load(Ordering::Acquire), 0);

        seam.shutdown_requested.store(true, Ordering::Release);
        assert!(seam.shutdown_requested.load(Ordering::Acquire));
        assert_eq!(seam.config_generation.fetch_add(1, Ordering::AcqRel) + 1, 1);

        // Tray PID 10, serving viewer PID 20, detached viewer PID 30.
        seam.viewers[0].owner.store(10, Ordering::Release);
        seam.viewers[1].owner.store(20, Ordering::Release);
        seam.viewers[2].owner.store(30, Ordering::Release);

        // Detached viewer 30 is alive -> blocks idle.
        assert!(seam.has_live_viewer_excluding(&[10, 20], |pid| pid == 30));
        // Once detached viewer 30 exits -> idle allowed.
        assert!(!seam.has_live_viewer_excluding(&[10, 20], |_| false));
    }

    #[test]
    fn preview_cursor_hover_packs_and_unpacks_custom_and_custom_active_bits() {
        let _the_section_is_mine = the_one_section();

        let previous = cursor_preview_hover();

        let active_only = PreviewCursorHover {
            image: false,
            video: false,
            engine: false,
            custom: false,
            custom_active: true,
            custom_settling: false,
        };
        assert!(
            !active_only.any(),
            "custom_active alone must not count as over_any_preview"
        );
        publish_preview_cursor_hover(active_only);
        assert_eq!(PREVIEW_HOVER.load(Ordering::Acquire), 1 << 4);
        assert_eq!(cursor_preview_hover(), active_only);

        let settling_only = PreviewCursorHover {
            image: false,
            video: false,
            engine: false,
            custom: false,
            custom_active: true,
            custom_settling: true,
        };
        assert!(
            !settling_only.any(),
            "custom_settling alone must not count as over_any_preview"
        );
        publish_preview_cursor_hover(settling_only);
        assert_eq!(PREVIEW_HOVER.load(Ordering::Acquire), (1 << 4) | (1 << 5));
        assert_eq!(cursor_preview_hover(), settling_only);

        let hit_and_active = PreviewCursorHover {
            image: false,
            video: false,
            engine: false,
            custom: true,
            custom_active: true,
            custom_settling: true,
        };
        assert!(hit_and_active.any(), "custom hit must count in any()");
        publish_preview_cursor_hover(hit_and_active);
        assert_eq!(
            PREVIEW_HOVER.load(Ordering::Acquire),
            (1 << 3) | (1 << 4) | (1 << 5)
        );
        assert_eq!(cursor_preview_hover(), hit_and_active);

        let all = PreviewCursorHover {
            image: true,
            video: true,
            engine: true,
            custom: true,
            custom_active: true,
            custom_settling: true,
        };
        publish_preview_cursor_hover(all);
        assert_eq!(PREVIEW_HOVER.load(Ordering::Acquire), 0b11_1111);
        assert_eq!(cursor_preview_hover(), all);

        publish_preview_cursor_hover(previous);
    }

    /// **A press is numbered before it is counted, and its answer is a number of its own.** A cold press
    /// drained before the Explorer hook has answered is one the preview loop puts back rather than one it
    /// pins nothing with: the count it gives back lands on the serving block, and the answer is noted
    /// against the press's number (see `PIN_PRESS_SEQ`, `note_pin_press_answered` and `requeue_presses`).
    ///
    /// The facts are this process's own copy in a test (see `LOCAL_FACTS`), so every number here is read
    /// against what it was before the call: another test in this binary may count a press beside it.
    #[test]
    fn a_pin_press_is_numbered_and_its_answer_covers_the_press_it_answers() {
        let _facts = the_input_facts();
        let seq_before = pin_press_seq();
        let answered_before = pin_press_answered_seq();
        assert!(
            answered_before <= seq_before,
            "no press is answered before it was counted"
        );

        note_a_pin_press();
        let counted = pin_press_seq();
        assert!(
            counted > seq_before,
            "a counted press is a number the answer can name"
        );

        note_pin_press_answered(counted);
        assert!(
            pin_press_answered_seq() >= counted,
            "the hook's answer covers the press it answered"
        );

        // The serving block is where the count lives, and putting a drained press back lands there.
        let block = the_serving_facts();
        let held = PIN_PRESSES.in_block(block).load(Ordering::Acquire);
        requeue_presses(2);
        assert!(
            PIN_PRESSES.in_block(block).load(Ordering::Acquire) >= held + 2,
            "the drained press is back on the count it was taken from"
        );
        let _ = take_presses();
    }

    /// **A counted press carries the moment it was pressed before its number goes up.** The snapshot
    /// fields are written and marked present before `PIN_PRESS_SEQ` is bumped, so a reader that sees
    /// the new number reads the press that number names; an unwritten snapshot is the zero value and
    /// is marked absent (see `note_a_pin_press_at` and `pin_press_snapshot`).
    #[test]
    fn a_pin_press_snapshot_round_trips_through_the_run_facts() {
        let _facts = the_input_facts();
        let fresh = SeamFacts::new();
        assert!(
            !fresh.pin_press_has_snapshot.load(Ordering::Acquire),
            "a run that has counted no press has no snapshot"
        );
        assert_eq!(fresh.pin_press_point.load(Ordering::Acquire), 0);
        assert_eq!(fresh.pin_press_wheel_tick.load(Ordering::Acquire), 0);
        assert!(!fresh.pin_press_keyboard_last.load(Ordering::Acquire));
        assert!(!fresh.pin_press_explorer_fg.load(Ordering::Acquire));

        assert_eq!(unpack_point(pack_point((-1234, 5678))), (-1234, 5678));
        assert_eq!(unpack_point(pack_point((0, 0))), (0, 0));

        let seq_before = pin_press_seq();
        let wheel_before = wheel_ticks_seen();
        note_a_pin_press_at((-42, 77), true);
        let snapshot = pin_press_snapshot();
        assert!(
            snapshot.has_snapshot,
            "the snapshot is marked present before the press is numbered"
        );
        assert_eq!(snapshot.point, (-42, 77));
        assert!(snapshot.explorer_fg);
        assert_eq!(snapshot.keyboard_last, keyboard_was_the_last_action());
        assert_eq!(snapshot.wheel_tick, wheel_before);
        assert!(pin_press_seq() > seq_before);
    }

    /// **A click's point and side are published before its ticket is bumped.** A reader that sees the
    /// new ticket sees the click they belong to, and a run that has counted no click holds zeros (see
    /// `note_a_click`).
    #[test]
    fn a_click_is_numbered_after_its_point_and_side_are_published() {
        let _facts = the_input_facts();
        let fresh = SeamFacts::new();
        assert_eq!(fresh.click_ticket.load(Ordering::Acquire), 0);
        assert_eq!(fresh.click_point.load(Ordering::Acquire), 0);
        assert!(!fresh.click_outside_ours.load(Ordering::Acquire));

        let before = click_ticket();
        note_a_click((-12, 345), true);
        assert_eq!(click_ticket(), before + 1);
        assert_eq!(click_point(), (-12, 345));
        assert!(click_outside_ours());

        note_a_click((67, -8), false);
        assert_eq!(click_ticket(), before + 2);
        assert_eq!(click_point(), (67, -8));
        assert!(!click_outside_ours());
    }
}
