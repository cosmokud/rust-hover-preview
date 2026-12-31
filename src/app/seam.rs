//! Seam between the shell side (tray main thread, Explorer hook loop, key/wheel hook threads) and the
//! preview side (preview loop thread; in a two-process run a separate viewer process,
//! `src/main.rs::run_a_viewer`): shared facts, message rings and named cross-side calls.
//!
//! What crosses is of three kinds. Facts: one `#[repr(C)]` `SeamFacts` (per-window `ViewerFacts`
//! blocks plus run-scoped rings, counters, switches and flags), kept in a pagefile-backed section
//! this run opens (`a_section_of_this_run`) or in `LOCAL_FACTS` for a process with none; accessors
//! sit beside their static, and `Fact`/`RunFact` handles hide which block a read lands in. Messages:
//! `PreviewMessage` (drained by the preview loop) and `TrayMessage` (drained by the Explorer hook
//! loop) over `preview_ring`/`tray_ring` or a process-local channel, with named manual-reset events
//! (`preview_channel_event`, `tray_channel_event`, `config_changed_event`, per-viewer
//! `-wake-<pid>`). Calls: the re-exports at the end of the module (`pub(crate) use`) name every call
//! one side makes of the other; callers stay on `crate::app::seam::*`, so a body can become a
//! message or fact without touching call sites.
//!
//! INVARIANT: no shared fact is read or written under a lock; low-level hook callbacks may take none.
//! The `Mutex`es guard only the local channels (`PREVIEW_SENDER`, `TRAY_CHANNEL`'s sender/receiver) and
//! the process-local `PIN_REPIN_ASKED` slot; `THE_INPUT_FACTS`/`THE_ONE_SECTION` are `#[cfg(test)]`.
//! GOTCHA: what is in here is the whole of what a second process is told; anything not in `SeamFacts`
//! or a ring stays process-local.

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

/// `owner` sentinel (`u32::MAX`, never a real pid) held while a claimed slot is reset before the new
/// pid is published.
const CLAIMING_OWNER: u32 = u32::MAX;

/// Facts of one window/viewer: one block of `SeamFacts::viewers`, `#[repr(C)]` atomics only.
///
/// INVARIANT: every field is an atomic (`AtomicU64`/`AtomicIsize` word-sized and aligned, `AtomicBool`
/// one byte; no pointers or process-local references), so the two processes mapping `SeamFacts` agree
/// on where every field starts in the same block address.
/// CONTRACT: a block is claimed once at start-up by the process standing in it (`claim_a_block`;
/// `owner` = pid, 0 = free, `CLAIMING_OWNER` mid-reset). `the_facts()` returns this process's block;
/// `Fact` handles resolve through `the_serving_facts()` unless given an explicit `in_block(block)`.
/// Run-wide facts live on `SeamFacts` and use `RunFact`.
#[repr(C)]
pub(crate) struct ViewerFacts {
    /// Owner pid of this block: 0 = free, `CLAIMING_OWNER` = mid-claim reset, else pid of the tray or
    /// viewer that claimed it once at start-up (see `claim_a_block`).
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
    /// Per-command counters of pin-key commands counted by the hook in this block: one `AtomicU32` per
    /// command index `0..PIN_COMMAND_COUNT` (rows of `PIN_KEY_COMMANDS` plus index 13
    /// `PIN_COMMAND_PIN_KEY`); drained by `take_pin_key_presses` on the tick that drains
    /// `PIN_WIN_CHORDS`, and acted on through `src/ui/preview_window/pin_window.rs::ask_pin`.
    /// GOTCHA: counters keep multiplicity only, not inter-command arrival order (drain emits indices
    /// ascending).
    pin_key_presses: [AtomicU32; PIN_COMMAND_COUNT],
    /// Per-chord counters of Win chords the hook took for this block's pin, one per chord index
    /// (`PIN_WIN_CHORD_COUNT`: 0 minimize, 1/2 move left/right); drained ascending by
    /// `take_pin_win_chords`.
    /// GOTCHA: a Win chord is the Shell's arrangement of the pin window, not a key of the pin's
    /// (`src/shell/key_input.rs::PinWinChord::counted`; decoded by
    /// `src/ui/preview_window/window_proc.rs::hook_pin_win_chord`).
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
    /// Pin path as a seqlock: `pin_path` holds one UTF-16 code unit per word, `pin_path_len` the unit
    /// count (`0` = no path), `pin_path_writing` the write counter (odd mid-write) so a reader can tell
    /// a whole name from a torn one (see `publish_the_pinned_path`, `a_pinned_path_and_writing_of`).
    pin_path: [AtomicU32; SEAM_PIN_PATH_UNITS],
    pin_path_len: AtomicU32,
    pin_path_writing: AtomicU32,
    /// File under the pointer as a seqlock in the same shape as `pin_path` (`SEAM_POINTER_PATH_UNITS`
    /// units, `len`, write counter): published by the hook so a cold pin key press has a file to name;
    /// read by `take_the_pointer_file` (see `publish_the_pointer_file`).
    pointer_path: [AtomicU32; SEAM_POINTER_PATH_UNITS],
    pointer_path_len: AtomicU32,
    pointer_path_writing: AtomicU32,
    /// Wheel-region boxes, each packed the way `PublishedRegion` packs one (see there); `NO_REGION` =
    /// no box, and any other value sets this block's `SeamFacts::wheel_region_blocks` bit.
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
    /// Packed `PreviewCursorHover` bits: `image`=1, `video`=2, `engine`=4, `custom`=8,
    /// `custom_active`=16, `custom_settling`=32 — which of this app's own surfaces the pointer stands on
    /// (see `cursor_preview_hover`).
    preview_hover: AtomicU32,
    /// Box of the preview surface on screen, `PublishedRegion`-packed (see `preview_screen_rect`).
    preview_rect: AtomicU64,
    /// `engine_page_runs`: the engine is drawing an HTML page that runs (published per tick by the
    /// viewer loop). `engine_page_drag`: a drag that began on such a page is still down (written by the
    /// Explorer hook, read by `src/ui/preview_window/pointer.rs::preview_pointer_hold`). See
    /// `ENGINE_PAGE_RUNS`, `ENGINE_PAGE_DRAG`.
    engine_page_runs: AtomicBool,
    engine_page_drag: AtomicBool,
    /// `engine_hwnd`: the engine's document window while one exists, else `0` (asked by the tray's
    /// key/press hooks; see `ENGINE_HWND`). `engine_showing`: the webview engine is showing a document
    /// (read by the stalled-preview sweep and `src/app/updates.rs::the_app_is_idle_with`; see
    /// `ENGINE_SHOWING`).
    engine_hwnd: AtomicIsize,
    engine_showing: AtomicBool,
    /// `text_preview_holding`: a text preview in full mode is on screen (`TEXT_PREVIEW_HOLDING`), held
    /// through the hold boxes below. `waiting_preview_holding`: the loading spinner is on screen
    /// (`MediaType::Loading`, `WAITING_PREVIEW_HOLDING`), held through `pointer_item_box`.
    text_preview_holding: AtomicBool,
    waiting_preview_holding: AtomicBool,
    /// Pointer-hold boxes (`PublishedRegion`-packed): `HoldRegions::publish` writes journey then preview
    /// (extra slots withdrawn); a pinned window publishes its single box into `hold_region_journey`
    /// (see `HOLD_REGION_JOURNEY`, `HOLD_REGION_PREVIEW`).
    hold_region_journey: AtomicU64,
    hold_region_preview: AtomicU64,
    /// Box the view drew the item under the pointer in, `PublishedRegion`-packed (see `POINTER_ITEM_BOX`).
    pointer_item_box: AtomicU64,
    /// Left-button state and monotonic press count, published by the hook's one reader of the buttons
    /// (`src/shell/explorer_hook/input.rs::pinned_mouse_buttons` ->
    /// `src/ui/preview_window/pin_drag.rs::publish_pin_media_press`; see `PIN_MEDIA_LEFT_DOWN`).
    pin_media_left_down: AtomicBool,
    pin_media_left_presses: AtomicU64,
    /// `GetTickCount64` ms since machine start of the preview loop's last tick, `0` = never ticked: a
    /// monotonic clock both processes read; no wall-clock step moves it (see `preview_stall_ms`).
    preview_alive_tick_ms: AtomicU64,
    /// Whether a cold pin press is owed a promotion through the synthetic hover it raised (see
    /// `COLD_PIN_PROMOTION_OWED`): published by the preview loop's `cold_promote_owed`, read by the
    /// Explorer hook's held-back one-shot hide so it does not tear the hover down first.
    cold_pin_promotion_owed: AtomicBool,
    /// Hit boxes of a standing pin's own buttons (`publish_pin_buttons`), each `PublishedRegion`-packed
    /// (`NO_REGION` where this pin has no such button); `pin_button_covers` consults `the_pin_block()`
    /// only.
    pin_buttons: [AtomicU64; PIN_BUTTONS],
}

// SAFETY: every field is an atomic (`Sync`), and nothing here is a reference into this process, which is
// what makes the same type usable as a section two processes map.
unsafe impl Sync for ViewerFacts {}

impl ViewerFacts {
    /// At-rest block: every counter 0/false, every box `NO_REGION`, `owner` 0.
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

    /// Reset every mutable field to its `new()` at-rest value (`owner` untouched) and clear this block's
    /// `wheel_region_blocks` bit (`sync_wheel_region_bit_for`).
    /// ORDER: runs while `owner` is `CLAIMING_OWNER` (`claim_a_block_with`) or this pid
    /// (`release_this_block`), before the new owner is stored.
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

    /// Whether any wheel region of this block holds a box (`!= NO_REGION`); feeds
    /// `sync_wheel_region_bit_for` -> `SeamFacts::wheel_region_blocks`.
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

/// Blocks in one run's `SeamFacts::viewers`: `DETACHED_VIEWERS` (cap on detached-window pids,
/// `DETACHED_VIEWER_PIDS`; each detached window keeps its block while it stands) + tray block + serving
/// viewer + two viewers possibly beginning before the notice retiring the previous one is read
/// (`DETACHED_VIEWERS + 4`).
/// CONTRACT: a block whose viewer has gone is reclaimed by the next `claim_a_block`; the bound is on
/// standing windows, not on viewers a run ever began.
const SEAM_VIEWERS: usize = DETACHED_VIEWERS + 4;

/// One run's shared facts: `viewers` blocks plus the run-scoped rings, counters, switches and flags.
///
/// INVARIANT: `#[repr(C)]` with atomics and `SeamRing`'s claimed cells only, no process-local
/// references; the section mapped by `a_section_of_this_run` is one `SeamFacts` at the same address in
/// every process.
/// CONTRACT: `viewers` holds one block per standing viewer (`SEAM_VIEWERS`). The tray claims block 0
/// too (a process needs a block for `the_facts()`), but publishes nothing into it: tray-side `Fact`
/// writes go to the serving viewer's block (`the_serving_facts`) or to every asked block (as
/// `note_a_pin_press_at` does). Run-scoped fields are reached through `RunFact`/`the_run_facts()`.
#[repr(C)]
pub(crate) struct SeamFacts {
    viewers: [ViewerFacts; SEAM_VIEWERS],
    /// Message rings (see `SeamRing`): `preview_ring` carries `PreviewMessage` to the preview loop,
    /// `tray_ring` carries `TrayMessage` to the Explorer hook loop; wakes are `preview_channel_event`
    /// and `tray_channel_event`.
    preview_ring: SeamRing,
    tray_ring: SeamRing,
    /// Run-wide bitset of held pin-key chords (one bit per chord slot; bound mouse buttons included).
    ///
    /// CONTRACT: set/cleared by `note_key_edge` (`src/shell/key_input.rs`); a press counts only on a
    /// 0->1 edge (`pin_first_press`), `resync_pin_main_down` clears a release no hook saw; the preview
    /// side reads `the_pin_key_is_down` (band hold, `A_PRESS_BAND_IS_HELD_FOR`). WHY run-wide: one hand
    /// across processes (see `PIN_MAIN_DOWN`).
    pin_main_down: AtomicU32,
    /// Run-wide count of preview-shortcut (`toggle_key`) presses not yet claimed: counted wherever the
    /// shortcut is pressed (`src/shell/key_input.rs::{note_toggle_edge, note_toggle_mouse_button}`), so
    /// one press flips the one setting once whichever preview loop claims it (`TOGGLE_PRESSES`).
    toggle_presses: AtomicU32,
    /// Run-wide count of unclaimed wheel notches counted by the wheel hook (`count_a_wheel_notch`, read
    /// by `wheel_ticks_seen`); the hook lives in a viewer process or the tray fallback (`WHEEL_TICKS`).
    wheel_ticks: AtomicU64,
    /// Run-wide flag: the Explorer hook loop is in its idle backoff wait (`HOOK_IDLE_BACKED_OFF`); the
    /// mouse/keyboard hooks clear it and wake the loop on an edge (`wake_the_hook_if_idle_backed_off`),
    /// so only the first edge signals.
    hook_idle_backed_off: AtomicBool,
    /// Bit per `viewers` index whose block publishes any wheel region (`PublishedRegion::publish` ->
    /// `sync_wheel_region_bit_for`; cleared on `ViewerFacts::reset`); one-load gate in
    /// `src/shell/wheel_input.rs::wheel_hook_proc` (`a_wheel_region_is_published`).
    wheel_region_blocks: AtomicU32,
    /// Monotonic ticket counter for input actions (`fetch_add(1) + 1`, so tickets start at 1):
    /// `note_a_keyboard_navigation_action`, `note_a_mouse_action`.
    input_action_ticket: AtomicU64,
    /// Ticket of the last keyboard navigation action over a listing (`note_a_keyboard_navigation_action`).
    last_keyboard_action: AtomicU64,
    /// Ticket of the last mouse action (`note_a_mouse_action`).
    last_mouse_action: AtomicU64,
    /// Ticket of the last selection/focus change a listing reported after applying input
    /// (`note_a_listing_selection_event`); `0` = none yet.
    selection_event_ticket: AtomicU64,
    /// Monotonic number of the last pin-key press a hook counted, bumped after its snapshot is stored
    /// (`PIN_PRESS_SEQ`).
    pin_press_seq: AtomicU64,
    /// Snapshot of the last counted pin-key press, stored (`Release`) before `pin_press_seq` is bumped
    /// (`note_a_pin_press_at`, read by `pin_press_snapshot`): `keyboard_last` = keyboard moved last,
    /// `explorer_fg` = a supported listing was in front, `point` = `pack_point`, `wheel_tick` =
    /// `wheel_ticks_seen()` at the press, `has_snapshot` = whether any press has been counted yet.
    pin_press_keyboard_last: AtomicBool,
    pin_press_explorer_fg: AtomicBool,
    pin_press_point: AtomicU64,
    pin_press_wheel_tick: AtomicU64,
    pin_press_has_snapshot: AtomicBool,
    /// Fields of the last pick click the mouse hook counted, written before `click_ticket` is bumped
    /// (`note_a_click`, `src/shell/wheel_input.rs::wheel_hook_proc`): monotonic ticket, `pack_point`
    /// point, and whether it landed outside this app's own windows.
    click_ticket: AtomicU64,
    click_point: AtomicU64,
    click_outside_ours: AtomicBool,
    /// Last `PIN_PRESS_SEQ` the Explorer hook answered (`note_pin_press_answered`); a press whose seq is
    /// above this is requeued by the loop rather than spent on an empty pointer file
    /// (`requeue_presses`, `PIN_PRESS_ANSWERED_SEQ`).
    pin_press_answered_seq: AtomicU64,
    /// Run-wide preview switch for browse dialogs (default on; `BROWSE_DIALOG_PREVIEWS`); run-scoped
    /// because a setting covers every window of the run.
    browse_dialog_previews: AtomicBool,
    /// Run-wide preview switch for voidtools Everything result windows (`EVERYTHING_PREVIEWS`).
    everything_previews: AtomicBool,
    /// Run-wide preview switch for Q-Dir panes (`Q_DIR_PREVIEWS`).
    q_dir_previews: AtomicBool,
    /// Run-wide preview switch for rustyfiles windows (`RUSTYFILES_PREVIEWS`).
    rustyfiles_previews: AtomicBool,
    /// Run-wide preview switch for Arke windows (`ARKE_PREVIEWS`).
    arke_previews: AtomicBool,
    /// Run-wide preview switch for other GPUI app windows (default off; `GPUI_APP_PREVIEWS`).
    gpui_app_previews: AtomicBool,
    /// When the run last saw a hover, preview or pin event: `GetTickCount64` ms since machine start,
    /// `0` = none recorded yet (answered as present, not away).
    /// UNIT: milliseconds, machine monotonic tick count (crosses processes; `Instant` is process-local
    /// and wall clock can step). Setting `Engine → Away Timer`.
    /// XREF: `src/app/afk.rs::{note_activity, the_run_is_away}`.
    last_activity_tick_ms: AtomicU64,
    /// Run-wide: a document viewer window is up in some viewer of the run (see `A_DOCUMENT_VIEWER_IS_UP`).
    document_viewer_up: AtomicBool,
    /// Run-wide: some viewer of the run may have a player process standing (`A_PLAYER_MAY_BE_RUNNING`).
    player_may_be_running: AtomicBool,
    /// Monotonic (wrapping) live-config revision counter: starts 0, bumped under the `CONFIG` lock by
    /// `bump_config_generation` (`src/config/mod.rs::commit_config`, manual-edit watcher); readers
    /// detect cross-process publishes (`config_generation`).
    config_generation: AtomicU64,
    /// Set by the tray's `request_shutdown` on graceful exit; preview loops poll `shutdown_requested()`
    /// and viewer main threads wait on `preview_shutdown_event` (`wait_for_the_viewer_exit`) before the
    /// job object kills them at tray exit.
    shutdown_requested: AtomicBool,
}

// SAFETY: every field is an atomic or a block of them (`SeamRing` cells are written only through their
// own claims, `SeamRing::push`); nothing here is a reference into this process, so the same type maps
// into a shared section.
unsafe impl Sync for SeamFacts {}

impl SeamFacts {
    /// At-rest run facts: blocks free, counters 0/false, every box `NO_REGION`; preview switches default
    /// on except `gpui_app_previews`.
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

    /// First block whose `owner` is `pid`; `None` for `pid` 0/`CLAIMING_OWNER` or no match (no liveness
    /// check here).
    fn facts_of_at(&'static self, pid: u32) -> Option<(usize, &'static ViewerFacts)> {
        if pid == 0 || pid == CLAIMING_OWNER {
            return None;
        }

        self.viewers
            .iter()
            .enumerate()
            .find(|(_, block)| block.owner.load(Ordering::Acquire) == pid)
    }

    /// Test-only wrapper over `facts_of_at` returning the block alone.
    #[cfg(test)]
    fn facts_of(&'static self, pid: u32) -> Option<&'static ViewerFacts> {
        self.facts_of_at(pid).map(|(_, block)| block)
    }

    /// Blocks a run-wide question is asked of (see `asked_blocks`): `[Some(own)]` when this process is a
    /// viewer (`a_viewer`), else every block whose owner is alive, or `[Some(own)]` when no slot has an
    /// owner at all (single-process run, tests).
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
            // GOTCHA: a block whose owner crashed keeps its last facts (`pin_up` included) because
            // nothing in that process withdrew them; skip it (owner_is_alive) or the stale pin gate,
            // box and buttons answer for the rest of the run. The next claim resets the block.
            if owner_is_alive(at, owner) {
                *slot = Some(block);
            }
        }

        // CONTRACT: no slot has an owner -> this process is the run (no section or lone run); ask its
        // own block (`the_facts`).
        if !any_claimed {
            blocks[0] = Some(own);
        }

        blocks
    }

    /// Claim a block for `pid`: a free slot first, then a slot whose owner is dead (`is_running`), else
    /// `None`.
    /// ORDER: CAS `owner` to `CLAIMING_OWNER` -> `reset()` -> store `pid` (`Release`), so readers never
    /// see a new pid over stale dead-viewer facts (see `claim_a_block_with`).
    fn claim_a_block(&self, pid: u32) -> Option<usize> {
        self.claim_a_block_with(pid, crate::app::engine_processes::is_running)
    }

    /// `claim_a_block` with injected liveness probe (tests call `claim_a_block_with(pid, |_| false)`).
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

    /// Whether a viewer begun now could claim a block: one is free, or one's owner is not alive (see
    /// `claim_a_block`; `CLAIMING_OWNER` slots are not counted).
    /// XREF: called by `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` before a pin
    /// becomes a window of its own (that window keeps its block; the tray begins another viewer for the
    /// hovers).
    fn a_block_can_be_had(&self) -> bool {
        self.viewers.iter().any(|block| {
            let owner = block.owner.load(Ordering::Acquire);
            owner == 0
                || (owner != CLAIMING_OWNER && !crate::app::engine_processes::is_running(owner))
        })
    }

    /// Whether any claimed block has an owner outside `exclude_pids` that `is_alive` answers live.
    /// Callers: `any_live_viewer_other_than` (shutdown wait, `src/main.rs`),
    /// `has_active_detached_viewer_with` (`src/app/updates.rs::the_app_is_idle_with`).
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

/// UTF-16 code units carried for a pin's path (`pin_path`, `SEAM_TEXT_UNITS`); a longer path publishes as
/// none (`len == 0`; see `publish_the_pinned_path`).
const SEAM_PIN_PATH_UNITS: usize = SEAM_TEXT_UNITS;

/// UTF-16 code units carried for the file under the pointer (`pointer_path`, `SEAM_TEXT_UNITS`); a longer
/// path publishes as none (see `publish_the_pointer_file`).
const SEAM_POINTER_PATH_UNITS: usize = SEAM_TEXT_UNITS;

/// Slots per `SeamRing` (64): how far a sender may be behind before a message is dropped rather than kept.
const SEAM_RING_SLOTS: usize = 64;

/// UTF-16 code units of text (path) one `SeamMessage` slot carries.
/// CONTRACT: `SeamMessage::with_text` returns `None` past this bound, so the message skips the ring and
/// falls through `send_preview_here` (delivered only if the sending process has a local preview loop; a
/// tray-sent long path is lost, traced by `note_a_name_a_slot_could_not_carry`).
const SEAM_TEXT_UNITS: usize = 512;

/// `i64` payload slots in a `SeamMessage` (10): the widest variant, `ShowKeyboard`, writes all 10;
/// `SeamMessage::of` truncates beyond this (round-trip tests guard).
const SEAM_NUMBERS: usize = 10;

/// Pin button hit-box slots per block: `src/text/audio_preview/card.rs::CARD_CONTROL_BOXES` (9) controls
/// of a sound's card, plus the caption button strip at index `PIN_BUTTONS - 1`
/// (`src/ui/preview_window.rs::publish_pin_button_boxes`; see `pin_button_covers`).
pub(crate) const PIN_BUTTONS: usize = 10;

/// One direction's fixed-slot message ring, shared across processes
/// (`SeamFacts::{preview_ring,tray_ring}`).
///
/// INVARIANT: `#[repr(C)]`, no pointers or allocation (slots are the storage); `claimed`/`read` are
/// wrapping monotonic counters (`claimed - read` = slots in use), `filled[slot]` = claim + 1 while
/// holding a message, 0 while empty.
/// CONTRACT: a full ring drops the message (returns `false`, traces via `note_a_lost_message`) and never
/// waits — senders may be low-level hook callbacks, and a hook blocked until the far side read would
/// stall every mouse message on the desktop. Senders may be several threads, so a slot is CAS-claimed
/// and the payload is written before `filled` publishes it (Release). One reader per ring in production:
/// the preview loop for `preview_ring`, the Explorer hook loop for `tray_ring` (`take_tray_messages`).
#[repr(C)]
struct SeamRing {
    /// Slots claimed so far (monotonic, wrapping): a claim takes slot `claimed % SEAM_RING_SLOTS`.
    claimed: AtomicU32,
    /// Slots read so far (monotonic, wrapping): `claimed - read` is the slots in use.
    read: AtomicU32,
    /// Per slot: one more than the claim that wrote it (`0` = empty). A reader waiting for
    /// `read.wrapping_add(1)` knows the payload is whole (Acquire).
    filled: [AtomicU32; SEAM_RING_SLOTS],
    /// The messages themselves, written only through a claimed slot's `UnsafeCell` (never via `&self`).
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

    /// Put `message` in the next free slot; `false` where the ring was full (traced via
    /// `note_a_lost_message`; see `SeamRing`).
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
        // SAFETY: the CAS claim above is this sender's alone; no other sender writes this slot until
        // `read` passes this turn, and the reader reads it only once `filled` names it (Release below).
        unsafe {
            self.slots[slot].get().write(message);
        }
        // CONTRACT: the Release store is what makes the payload whole; nothing reads the slot before it.
        // GOTCHA: after 2^32 claims `claimed.wrapping_add(1)` wraps to 0, the value a reader reads as
        // empty; upgrade to a wider counter if one direction of a session ever carries that many.
        self.filled[slot].store(claimed.wrapping_add(1), Ordering::Release);
        true
    }

    /// Take the next message in claim order, or `None` where the next slot holds nothing yet.
    fn pop(&self) -> Option<SeamMessage> {
        let read = self.read.load(Ordering::Relaxed);
        let slot = read as usize % SEAM_RING_SLOTS;
        if self.filled[slot].load(Ordering::Acquire) != read.wrapping_add(1) {
            return None;
        }

        // SAFETY: `filled` named this claim (Acquire), so the payload is whole and no sender touches the
        // slot again until the `read` Release store below passes this turn.
        let message = unsafe { self.slots[slot].get().read() };
        self.read.store(read.wrapping_add(1), Ordering::Release);
        Some(message)
    }
}

/// Process-local run facts, used when no section exists or was opened (`MAPPED_FACTS` null): every test
/// without a section and any start-up that could not open one.
static LOCAL_FACTS: SeamFacts = SeamFacts::new();

/// Mapped `SeamFacts` view once this process opened/joined the run's section, else null (see
/// `the_run_facts`).
static MAPPED_FACTS: AtomicPtr<SeamFacts> = AtomicPtr::new(std::ptr::null_mut());

/// Index in `SeamFacts::viewers` of the block this process claimed, or `NO_BLOCK`; written once by
/// `claim_a_block`, left set by `release_this_block`.
static THE_OWN_BLOCK: AtomicUsize = AtomicUsize::new(NO_BLOCK);

/// `THE_OWN_BLOCK` sentinel: no block claimed; `the_facts` then falls back to `viewers[0]` (tests, a run
/// without a section, or a claim that failed).
const NO_BLOCK: usize = usize::MAX;

/// Handle of the run's pagefile-backed section (`a_section_of_this_run` / `join_the_seam_section`), kept
/// open for process lifetime.
///
/// INVARIANT: never closed. A view does not keep the section name; the last handle does, even while views
/// stay mapped. Closing it would leave this process reading the same pages while other processes'
/// `OpenFileMappingW(the_seam_name)` fails: a viewer cannot join and exits drawing nothing
/// (`src/main.rs::run_a_viewer`), and the tray's rings become a section no one can reach
/// (`src/app/viewer.rs::make_sure_a_viewer_is_standing`). The last handle going is the run ending.
static THE_SECTION_HANDLE: AtomicIsize = AtomicIsize::new(0);

/// This process's own block: `THE_OWN_BLOCK` of the run facts (`MAPPED_FACTS` section or `LOCAL_FACTS`).
///
/// CONTRACT: `MAPPED_FACTS`/`THE_OWN_BLOCK` are written once at start-up before publishing threads start;
/// each call is one pointer load, one atomic load and one array index, no lock (hook callbacks call it).
pub(crate) fn the_facts() -> &'static ViewerFacts {
    let run = the_run_facts();
    let own = THE_OWN_BLOCK.load(Ordering::Acquire);

    match run.viewers.get(own) {
        Some(block) => block,
        // CONTRACT: `THE_OWN_BLOCK` is `NO_BLOCK` (no section: `LOCAL_FACTS`, tests) or out of range ->
        // fall back to `viewers[0]`.
        None => &run.viewers[0],
    }
}

/// Block that `Fact` handles resolve to: the block of `the_viewer_process()` while its owner is alive,
/// else `the_facts()`.
///
/// CONTRACT: in a viewer `the_viewer_process()` is its own pid (`THE_VIEWER == 0`), so a viewer (detached
/// window included) reads and writes its own block; in the tray it is the serving viewer's pid, so
/// tray-side `Fact` accesses land in the serving viewer's block. A dead serving viewer or none noted
/// falls back to `the_facts()` (tray's own at-rest block), never a crashed viewer's last facts
/// (`owner_is_alive`).
fn the_serving_facts() -> &'static ViewerFacts {
    let run = the_run_facts();
    if let Some((at, block)) = run.facts_of_at(the_viewer_process()) {
        if owner_is_alive(at, block.owner.load(Ordering::Acquire)) {
            return block;
        }
    }
    the_facts()
}

/// Reuse window in ms for a block owner's cached liveness answer (see `owner_is_alive`).
const OWNER_ALIVE_FOR_MS: u64 = 500;

/// One cached liveness answer per viewer block, packed: owner pid bits 0..31, answer bit 32, checked
/// `tick_millis() & 0x7fff_ffff` bits 33..63 (see `owner_is_alive`).
static OWNER_ALIVE_CACHE: [AtomicU64; SEAM_VIEWERS] = [const { AtomicU64::new(0) }; SEAM_VIEWERS];

/// Whether the process `owner` that claimed block `at` is still running.
///
/// CONTRACT: `0`/`CLAIMING_OWNER` -> false; own pid -> true (no syscall); else cached per block for
/// `OWNER_ALIVE_FOR_MS` in `OWNER_ALIVE_CACHE`, then `crate::app::engine_processes::is_running` (one
/// `OpenProcess` + `GetExitCodeProcess`, no lock or allocation; a refused open counts as alive).
/// WHY cached: `the_pin_is_up`, `the_serving_facts`, `blocks` and the hook tick ask repeatedly; the cache
/// bounds that to one query per live block per 500 ms. GOTCHA: a crashed viewer's block stays claimed with
/// its last facts; callers skip it through this check (see `SeamFacts::blocks`).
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

/// Blocks a run-wide pin/key question is asked of (`SeamFacts::blocks`): every standing block in the
/// tray, only this process's own block in a viewer (`this_process_is_a_viewer`).
///
/// CONTRACT: a pin is one window of this run wherever it stands, so the tray scans every live block
/// before answering no pin is up / no button is under the press / the foreground is no pin's; a viewer
/// asks about its own window only. Dead owners are skipped (`owner_is_alive`).
fn asked_blocks() -> [Option<&'static ViewerFacts>; SEAM_VIEWERS] {
    the_run_facts().blocks(the_facts(), this_process_is_a_viewer())
}

/// Whether this process is a viewer rather than the tray: `THE_RUN != 0`, set by `join_the_seam_section`
/// when joining the tray's section; `asked_blocks` then returns its own block only.
fn this_process_is_a_viewer() -> bool {
    THE_RUN.load(Ordering::Acquire) != 0
}

/// Run facts: the mapped section (`MAPPED_FACTS`) where this process opened or joined one, else
/// `LOCAL_FACTS`.
/// CONTRACT: set once at start-up before publishing threads start; one pointer load, no lock (hook
/// callbacks call it).
fn the_run_facts() -> &'static SeamFacts {
    let mapped = MAPPED_FACTS.load(Ordering::Acquire);
    if mapped.is_null() {
        return &LOCAL_FACTS;
    }

    // SAFETY: `mapped` was set once from a `SeamFacts` view this process mapped and never unmapped
    // (`MAPPED_FACTS`), and the section is written only as `SeamFacts`.
    unsafe { &*mapped }
}

/// Claim a block of the run's facts for this process, store its index in `THE_OWN_BLOCK` (Release) and
/// answer it (see `SeamFacts::claim_a_block`).
fn claim_a_block() -> Option<&'static ViewerFacts> {
    let at = the_run_facts().claim_a_block(std::process::id())?;
    THE_OWN_BLOCK.store(at, Ordering::Release);
    Some(&the_run_facts().viewers[at])
}

/// Give this process's block back at rest: `reset()` (all boxes `NO_REGION`, flags/counts clear, own
/// `wheel_region_blocks` bit cleared) then `owner = 0`, so the next viewer reclaims it with no stale pin
/// box, handle or key owner. No-op when `THE_OWN_BLOCK` is unset/out of range or owned by another pid.
/// CONTRACT: `THE_OWN_BLOCK` keeps the index, so a straggler thread's `the_facts()` still writes this
/// at-rest block, not `viewers[0]`. Caller: `src/main.rs::run_a_viewer` shutdown.
pub(crate) fn release_this_block() {
    let at = THE_OWN_BLOCK.load(Ordering::Acquire);
    let Some(block) = the_run_facts().viewers.get(at) else {
        return;
    };
    if block.owner.load(Ordering::Acquire) != std::process::id() {
        return;
    }

    // ORDER: reset while this pid still owns the block, then publish owner 0: no viewer can claim the
    // slot while its old facts are still in it.
    block.reset();
    block.owner.store(0, Ordering::Release);
}

/// Whether a viewer begun now could claim a block (see `SeamFacts::a_block_can_be_had`); caller
/// `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`.
pub(crate) fn a_block_can_be_had() -> bool {
    the_run_facts().a_block_can_be_had()
}

/// Snapshot of the `viewers[at]` fields `with_a_stale_block_and_a_live_pin` overwrites, restored by
/// `TwoBlocksPutBack`.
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

/// Restores both `BlockSnapshot`s on drop (guard returned by `with_a_stale_block_and_a_live_pin`).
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

/// Stand two blocks for a test and restore them when it returns. Block 0: dead viewer's block (owner
/// `0x00DE_AD01`), `PIN_UP` false, stale `pin_window_box` and `pin_buttons[0]` in `stale_box`, bubble/menu
/// `0x1B0B`/`0x1A0A`. Block 1: live pin's block (owner = current pid), `PIN_UP` true, `pin_window_box` in
/// `live_box`, `pin_buttons[0]` = `NO_REGION`, bubble/menu `0x2B0B`/`0x2A0A`.
/// ORDER: takes `src/ui/preview_window/tests::the_room_to_itself()` then `THE_ONE_SECTION`.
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

/// Count one pin-key press, reading the cursor (`GetCursorPos`) and the foreground listing here; test
/// helper (`#[allow(dead_code)]` outside tests) — hooks call `note_a_pin_press_at`.
/// CONTRACT: delegates to `note_a_pin_press_at(point, foreground)` with
/// `src/shell/explorer_hook/window_state.rs::is_foreground_explorer()`; a failed cursor read uses
/// `(0, 0)`.
/// XREF: `note_a_pin_press_at`, `PIN_PRESSES`, `PIN_PRESS_SEQ`, `PIN_PRESS_ANSWERED_SEQ`.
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

/// Count one pin-key press with the press-time snapshot (`PinPressSnapshot`: keyboard/mouse choice,
/// supported listing in front, point, wheel count; see `PIN_PRESS_SEQ`).
///
/// ORDER: store the five snapshot fields (`Release`), bump `PIN_PRESS_SEQ` (`Release`), then
/// `count_a_pin_press_in(asked_blocks())` (counts `PIN_PRESSES` in every asked block and calls
/// `wake_the_viewer_of(block)`), then `wake_tray`.
/// WHY: a cold press is answered a tick later; a fast scroll or mouse move between press and answer
/// must not flip the snapshot the press named (`pin_press_snapshot` sees it through `PIN_PRESS_SEQ`).
/// `wake_tray` lets a held-back hook loop, asleep on `wait_for_the_tray`, answer the press on the next
/// tick rather than after its sleep.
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

/// Press-time facts of one counted pin-key press (`note_a_pin_press_at`, `pin_press_snapshot`);
/// `has_snapshot` is false before the first press.
#[derive(Clone, Copy, Default, PartialEq, Eq, Debug)]
pub(crate) struct PinPressSnapshot {
    pub(crate) keyboard_last: bool,
    pub(crate) explorer_fg: bool,
    pub(crate) point: (i32, i32),
    pub(crate) wheel_tick: u64,
    pub(crate) has_snapshot: bool,
}

/// Snapshot of the last counted pin-key press (see `note_a_pin_press_at`).
/// ORDER: caller has loaded `PIN_PRESS_SEQ` with `Acquire` (`pin_press_seq`), so the snapshot fields,
/// stored `Release` before that bump, belong to the press the number names.
pub(crate) fn pin_press_snapshot() -> PinPressSnapshot {
    PinPressSnapshot {
        keyboard_last: PIN_PRESS_KEYBOARD_LAST.load(Ordering::Acquire),
        explorer_fg: PIN_PRESS_EXPLORER_FG.load(Ordering::Acquire),
        point: unpack_point(PIN_PRESS_POINT.load(Ordering::Acquire)),
        wheel_tick: PIN_PRESS_WHEEL_TICK.load(Ordering::Acquire),
        has_snapshot: PIN_PRESS_HAS_SNAPSHOT.load(Ordering::Acquire),
    }
}

/// Note a pick click the mouse hook saw (`src/shell/wheel_input.rs::wheel_hook_proc`): left/right press, or
/// middle press not bound as the pin key — the point it landed at and whether it landed outside this app's
/// own windows (detached windows note none).
/// ORDER: `CLICK_POINT` and `CLICK_OUTSIDE_OURS` stored `Release`, then `CLICK_TICKET` bumped (`Release`);
/// a reader seeing the new ticket (`click_ticket`) sees that click's `click_point`/`click_outside_ours`.
pub(crate) fn note_a_click(point: (i32, i32), outside_ours: bool) {
    CLICK_POINT.store(pack_point(point), Ordering::Release);
    CLICK_OUTSIDE_OURS.store(outside_ours, Ordering::Release);
    CLICK_TICKET.fetch_add(1, Ordering::Release);
}

/// Ticket of the last pick click the mouse hook counted (`note_a_click`); monotonic from 0.
pub(crate) fn click_ticket() -> u64 {
    CLICK_TICKET.load(Ordering::Acquire)
}

/// Screen point the last pick click landed at, unpacked from `pack_point` (`note_a_click`).
pub(crate) fn click_point() -> (i32, i32) {
    unpack_point(CLICK_POINT.load(Ordering::Acquire))
}

/// Whether the last pick click landed outside this app's own windows (`note_a_click`).
pub(crate) fn click_outside_ours() -> bool {
    CLICK_OUTSIDE_OURS.load(Ordering::Acquire)
}

/// Pack a screen point into one word: `x as u32` in bits 0..31, `y as u32` in bits 32..63 (sign round-trips
/// through `i32`).
fn pack_point(point: (i32, i32)) -> u64 {
    (point.0 as u32 as u64) | ((point.1 as u32 as u64) << 32)
}

/// Unpack a `pack_point` word into signed screen coordinates.
fn unpack_point(packed: u64) -> (i32, i32) {
    ((packed as u32) as i32, ((packed >> 32) as u32) as i32)
}

/// Count one press of the pin key in every block of `blocks`: `PIN_PRESSES.fetch_add(1, AcqRel)` and
/// `wake_the_viewer_of(block)` (see `note_a_pin_press_at`).
fn count_a_pin_press_in(blocks: [Option<&'static ViewerFacts>; SEAM_VIEWERS]) {
    for block in blocks.iter().flatten() {
        PIN_PRESSES.in_block(block).fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// Ask the pin to come down in every asked block (`PIN_END_REQUESTED.store(true)`); the preview loop
/// swaps the flag and ends the pin via `end_pin_state(Reason::Asked)` unless detached (see
/// `PIN_END_REQUESTED`). Caller: `src/ui/preview_window/requests.rs::request_pin_end`.
pub(crate) fn ask_the_pin_to_come_down() {
    ask_the_pin_to_come_down_in(asked_blocks());
}

/// Write `PIN_END_REQUESTED` into each block of `blocks` (see `ask_the_pin_to_come_down`).
fn ask_the_pin_to_come_down_in(blocks: [Option<&'static ViewerFacts>; SEAM_VIEWERS]) {
    for block in blocks.iter().flatten() {
        PIN_END_REQUESTED
            .in_block(block)
            .store(true, Ordering::Release);
    }
}

/// Ask the pin's menu to come down in every asked block (`PIN_MENU_DISMISS_REQUESTED.store(true)`; see
/// there). Caller: `src/ui/preview_window/requests.rs::request_pin_menu_dismiss`.
pub(crate) fn ask_the_pin_menu_to_come_down() {
    for block in asked_blocks().iter().flatten() {
        PIN_MENU_DISMISS_REQUESTED
            .in_block(block)
            .store(true, Ordering::Release);
    }
}

/// Process-local ask for a standing document pin to be re-taken-up through a hover of its file in the
/// other document mode (`bool` = `full`): `Some((path, full))`.
///
/// CONTRACT: written by `ask_for_a_repin` from `src/ui/preview_window/pin_bubble.rs::switch_document_mode`
/// (document mode menu row / caption `FullMode`), overwriting any earlier ask; taken once by the preview
/// loop's next tick (`take_the_repin_ask`, `src/ui/preview_window/event_loop.rs`), which acts only while
/// that pin is up on `path`: ends it (`end_pin_state(Reason::Asked)`), raises a synthetic hover of the
/// file and promotes it back to a pin in mode `full`.
/// WHY process-local slot, not a block fact: asker (pin window, detached window included) and answering
/// loop are the same process; a path exceeds `SEAM_TEXT_UNITS` and no other process uses it.
static PIN_REPIN_ASKED: Lazy<Mutex<Option<(PathBuf, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Store a repin ask for `path` in document mode `full` (overwrites any earlier; ignored if the mutex is
/// poisoned; see `PIN_REPIN_ASKED`).
pub(crate) fn ask_for_a_repin(path: PathBuf, full: bool) {
    if let Ok(mut asked) = PIN_REPIN_ASKED.lock() {
        *asked = Some((path, full));
    }
}

/// Take the pending repin ask (cleared on read; `None` if none or poisoned; see `PIN_REPIN_ASKED`).
pub(crate) fn take_the_repin_ask() -> Option<(PathBuf, bool)> {
    PIN_REPIN_ASKED
        .lock()
        .ok()
        .and_then(|mut asked| asked.take())
}

/// Create and map the shared section this run's facts live in (`a_section_of_this_run`), publish into it
/// from here on and claim the tray's block; `false` leaves `MAPPED_FACTS` null (`LOCAL_FACTS`).
///
/// CONTRACT: the section name carries this run's pid (`the_seam_name`), so a second run creates its own;
/// the object lives until its last handle closes (`THE_SECTION_HANDLE`). Called once at start-up before
/// publishing threads start; `src/main.rs` turns `false` into a single-process run that draws its own
/// previews (`the_seam_is_open` -> `src/app/viewer.rs::begin_the_viewer`).
pub(crate) fn open_the_seam_section() -> bool {
    // ORDER: the three named events (preview channel, tray channel, config) exist before any viewer can
    // signal or wait on them: a named event is one object whichever process creates it first, so only
    // its existence before the first signal matters. The readiness event is per-viewer (`-up-<viewer>`)
    // and created by whichever side asks first (see `preview_ready_event`).
    let _ = preview_channel_event();
    let _ = tray_channel_event();
    let _ = config_changed_event();

    let Some(facts) = a_section_of_this_run() else {
        return false;
    };
    MAPPED_FACTS.store(facts, Ordering::Release);
    // The tray claims block 0 of its own section; the serving viewer claims the next (`claim_a_block`).
    let _ = claim_a_block();
    true
}

/// Join the section the tray opened (named for the tray pid passed as `--viewer <tray_pid>`,
/// `src/app/detach.rs::parse`) and publish into it from here on.
///
/// CONTRACT: a viewer never creates a section; `OpenFileMappingW` failure (and a failed `MapViewOfFile`
/// or block claim) answers `false`, and `src/main.rs::run_a_viewer` returns without drawing anything.
/// Called once at viewer start, before any publishing thread is begun. Records `tray` in `THE_RUN` first,
/// so `the_seam_name` names the tray's objects and `this_process_is_a_viewer()` is true.
pub(crate) fn join_the_seam_section(tray: u32) -> bool {
    THE_RUN.store(tray, Ordering::Release);
    // ORDER: open the three named events before any send can signal them (same objects as the tray's,
    // whichever process creates first). The readiness event is this process's own, created where set
    // (`preview_ready_event`, `note_the_preview_loop_is_up`).
    let _ = preview_channel_event();
    let _ = tray_channel_event();
    let _ = config_changed_event();

    let name = the_seam_name("");
    let size = size_of::<SeamFacts>();

    // SAFETY: opens by name the section this run's own tray created, read/write; `name` is a live
    // NUL-terminated UTF-16 buffer (`the_seam_name`). Creates nothing: a name nothing holds fails.
    let Ok(mapped) =
        (unsafe { OpenFileMappingW(FILE_MAP_ALL_ACCESS.0, false, PCWSTR(name.as_ptr())) })
    else {
        return false;
    };

    // SAFETY: whole view of the run section handle `mapped` names; nothing is dereferenced here.
    let view = unsafe { MapViewOfFile(mapped, FILE_MAP_ALL_ACCESS, 0, 0, size) };
    // INVARIANT: handle kept open for process lifetime, not closed after mapping: the view does
    // not keep the section name alive, the handle does (see `THE_SECTION_HANDLE`).
    THE_SECTION_HANDLE.store(mapped.0 as isize, Ordering::Release);
    if view.Value.is_null() {
        return false;
    }

    MAPPED_FACTS.store(view.Value.cast::<SeamFacts>(), Ordering::Release);
    // INVARIANT: block claimed before any publishing thread of this viewer starts; a block with
    // another live viewer as owner must never be written (see `claim_a_block`,
    // `SeamFacts::claim_a_block`).
    if claim_a_block().is_some() {
        return true;
    }

    // WHY trace: a viewer that stops here draws nothing; a run whose blocks are all owned cannot
    // hold another viewer's previews.
    eprintln!("seam: every block of the run's facts is stood in; this viewer stops");
    false
}

/// Map this run's pagefile-backed section (`the_seam_name("")`) and initialize it with
/// `SeamFacts::new()`, or `None` if creation/mapping fails.
///
/// CONTRACT: returns the mapped whole `SeamFacts` (atoms, two rings, viewer blocks with owner 0).
/// `#[repr(C)]` layout is shared by every process of the run; atomics and ring claims let readers
/// see whole values without locks. `SeamFacts::new()` writes `NO_REGION` for every box, so a box
/// that was never published reads as no box rather than as one at the origin.
fn a_section_of_this_run() -> Option<*mut SeamFacts> {
    let name = the_seam_name("");
    let size = size_of::<SeamFacts>();

    // SAFETY: pagefile-backed section (`INVALID_HANDLE_VALUE`), named by this run's NUL-terminated
    // UTF-16 `name` (`the_seam_name`), sized to one `SeamFacts`, default security descriptor, no
    // existing file handle; write access is this user's own.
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

    // SAFETY: whole view of the section handle just created, mapped read/write for this process.
    let view = unsafe { MapViewOfFile(mapping, FILE_MAP_ALL_ACCESS, 0, 0, size) };
    // INVARIANT: section handle kept open for process lifetime; the name disappears when the last
    // handle closes even while views remain mapped (see `THE_SECTION_HANDLE`).
    THE_SECTION_HANDLE.store(mapping.0 as isize, Ordering::Release);
    if view.Value.is_null() {
        return None;
    }

    let facts = view.Value.cast::<SeamFacts>();
    // SAFETY: fresh view of one whole `SeamFacts`; initialization runs before any viewer is
    // spawned (tests serialize on `THE_ONE_SECTION`), so writing the at-rest value cannot race a
    // reader.
    // shortcut: the section is nameable from `CreateFileMappingW`, one call before `facts.write`;
    // an opener in that window would read zeroes. Safe today: `open_the_seam_section` runs before
    // any viewer is spawned, and tests serialize on `THE_ONE_SECTION`. Upgrade to a name-less-until-
    // written section if a second process may open while the creator is still starting.
    unsafe {
        facts.write(SeamFacts::new());
    }

    Some(facts)
}

/// A published `ViewerFacts` field, named by a projection fn instead of duplicated per block.
///
/// CONTRACT: `Deref` resolves `the_serving_facts()` (this process's block in a viewer; the serving
/// viewer's block in the tray, falling back to `the_facts()` when none is alive) then calls the
/// projection. `in_block` reads an explicit block. Cost is that resolution (pointer/index plus
/// cached owner liveness) and one indirect call; safe from hook callbacks.
/// GOTCHA: which block a handle answers with is its meaning: `Fact` is the serving block, while
/// facts about any window of the run (a pin wherever it stands) are asked of `asked_blocks`, or of
/// a block found by `PublishedRegion::the_block_over` / `the_pin_of_the_window`. Target type is
/// checked by the compiler (no runtime index to get wrong); a handle is used as the static it
/// replaced was, by dereferencing to it.
pub(crate) struct Fact<T: 'static> {
    home: fn(&'static ViewerFacts) -> &'static T,
}

impl<T: 'static> Fact<T> {
    const fn of(home: fn(&'static ViewerFacts) -> &'static T) -> Self {
        Self { home }
    }

    /// Project this field from an explicit `block` (not the serving block) when the caller has
    /// settled which window's fact it means; e.g. a notch over a box from
    /// `PublishedRegion::the_block_over`, or a pin key command for the block from
    /// `the_pin_of_the_window`.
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

/// A run-level `SeamFacts` field (not per-window), named by a projection fn.
///
/// WHY distinct from `Fact`: `Deref` always reads `the_run_facts()` (mapped section if any, else
/// `LOCAL_FACTS`); one handle type over both structs could not tell a reader whose window's fact
/// it addresses.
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
    /// Hover of the file under the pointer; opened from cursor point `(x, y)`.
    ///
    /// CONTRACT: `Option<AvoidRegion>` is measured by the hook off the hovered item
    /// (`src/shell/explorer_hook/views.rs::HoveredItem::avoid_box` via
    /// `src/shell/explorer_hook/shell_views.rs::avoid_box_under_cursor`): `AvoidMode::Off` ->
    /// `None`; `Filename` -> drawn-name box (cut to drawn width); `FilenameColumn` -> name column
    /// box; `Details` -> all text pieces the item draws (`ItemText::all`); falls back to item
    /// bounds when the view reports no text. Also `None` when no item is resolved at the cursor,
    /// or a loop-synthesized hover (cold-pin promotion / repin) passes `None`.
    /// GOTCHA: `column` is true only for a column mode in a view drawing columns; a column spans
    /// every row, so side steps are clear by construction and over/under steps count as clear only
    /// while their span stays outside the column. Candidates rank by (1) clear of cursor (mouse
    /// hovers prefer a way keeping the pointer off it), (2) clear of column, (3) largest preview
    /// area, (4) shortest Manhattan step; no usable candidate returns the input layout unchanged
    /// (no resize).
    /// XREF: `src/ui/preview_window/pointer.rs::AvoidRegion`,
    /// `src/ui/preview_window/layout.rs::avoiding_text`.
    Show(PathBuf, i32, i32, Option<AvoidRegion>),
    /// Keyboard hover of the focused item: item box `(left, top, right, bottom)` on screen, avoid
    /// region, and `columns` (`src/shell/explorer_hook/views.rs::HoveredItem::draws_columns` from
    /// `ItemText::columns`: the view writes columns beside the name, e.g. a `Details`/`Content` row).
    ///
    /// CONTRACT: `avoid` is always `Some` from the hook
    /// (`src/shell/explorer_hook/views.rs::HoveredItem::keyboard_avoid_box`): `AvoidMode::Off` is
    /// read as `Filename`; falls back to item bounds when the view reports no text.
    /// `columns && width >= 4 * height` makes
    /// `src/ui/preview_window/layout.rs::compute_keyboard_layout` treat the item as a row and anchor
    /// the preview past `avoid.right` (else on the item box/middle). Avoidance runs `avoiding_text`
    /// with the region as item text, never as a view column.
    ShowKeyboard(PathBuf, i32, i32, i32, i32, Option<ScreenRegion>, bool),
    Hide,
    Refresh,
    /// Preview type gates changed (`PreviewType` switched or reset); handled on the preview loop.
    ///
    /// CONTRACT: hover — with no newer message in hand, if its current kind is disabled (or the
    /// engine kind of the shown path is disabled), the current `Show` is replayed so layout drops
    /// it; other kinds untouched. Pin —
    /// if its kind or engine kind is disabled, ends the pin (`Reason::SwitchedOff`) because there
    /// is no hover to replay from. Sent by `src/ui/preview_window/requests.rs::refresh_preview_types`.
    RefreshTypes,
    /// Office preview kind or engine choice switched away: ask the preview process to end its
    /// Office engines.
    ///
    /// CONTRACT: handled by `src/engines/office_render/worker.rs::stop_engines` on the preview
    /// loop (refuses in-flight/queued whole requests, ends owned Office app processes, wakes
    /// worker). Only the viewer can end them (its children). GOTCHA: Office engines only; the
    /// browser engine reads its gate directly and is not messaged here. Sent by
    /// `src/shell/tray/commands/toggles.rs::toggle_preview_type` (`Document` off),
    /// `src/shell/tray/commands/setters.rs::{reset_settings_from_tray, set_office_engine,`
    /// `set_office_engine_path, set_artcraft_engine_path}` when Office choice leaves Microsoft
    /// Office or moves path.
    StopEngines,
    /// `Render HTML` row or `Text` kind switched off: take down the hover's browser-engine page.
    ///
    /// CONTRACT: handled by `src/ui/preview_window/requests.rs::hide_html_page` ->
    /// `src/engines/webview_preview/pages.rs::hide_html_preview`; no-op while a pin is up (pin
    /// previews are left standing; only the `Text` kind gate ends one via `RefreshTypes`). Sent by
    /// `src/shell/tray/commands/toggles.rs::{toggle_render_html, toggle_preview_type}` through
    /// `src/ui/preview_window/requests.rs::refresh_render_html`.
    HideHtmlPage,
    /// A cache budget was lowered: trim caches now in the preview process rather than on next use.
    ///
    /// CONTRACT: handled by `src/ui/preview_window/requests.rs::trim_caches` on the preview loop:
    /// trims document/image/others caches, releases idle surfaces, and trims working set when
    /// idle caches clear (each cache reads its own budget). WHY on the loop: caches and the page a
    /// hover is waiting for belong to the viewer; a trim in the tray would not see the held page.
    /// Sent by image/document/image-disk/others cache setters in
    /// `src/shell/tray/commands/setters.rs`.
    TrimCaches,
    /// Nothing hovered and no pin up: kill a player process that outlived its hover.
    ///
    /// CONTRACT: only the spawning process knows `VIDEO_PID`, so the hook asks
    /// (`src/shell/explorer_hook/main_loop.rs`) and the loop kills only when no preview, load,
    /// player start, pin, or pin take-up is in flight (`a_stray_player_may_be_killed`); calls
    /// `src/ui/preview_window/ffplay_window.rs::kill_stray_video_process` (verifies image name
    /// before ending mpv/ffplay). GOTCHA: the hook sweep is gated on `!the_pin_is_up()`; the
    /// loop's guards spare a pin's player.
    KillStrayPlayer,
    /// Pin key take-up from a hover (`arriving: true`) or a new file swapping onto a standing
    /// pin (`arriving: false`).
    ///
    /// CONTRACT: converts the current preview into a pin window (caption, movable; topmost per
    /// `pin_always_on_top`) or updates it. `rect` is the hover's box when arriving (picture does
    /// not move) and the pin's existing box fitted to the new file on a swap. While pinned, hover
    /// `Show`/`ShowKeyboard` are dropped (`src/ui/preview_window/media_types.rs::hover_is_shown`).
    /// GOTCHA: `arriving: true` is the pin key's own request
    /// (`src/ui/preview_window/pin_lifecycle.rs::pin_what_is_on_screen`) and comes with no pin
    /// standing; `arriving: false` comes from `src/ui/preview_window/pin_install.rs::install_pinned_media`
    /// swap and is refused if the pin ended before install
    /// (`src/ui/preview_window/pin_lifecycle.rs::the_pin_takes_the_file_up(arriving) == arriving || pinned()`;
    /// watchdog ends a hung pin from its own thread).
    Pin {
        path: PathBuf,
        rect: ScreenRegion,
        arriving: bool,
    },
    /// Pin key pressed with no preview on screen to take up: cold-pin fallback builds a pin from
    /// the pointer file alone.
    ///
    /// CONTRACT: path originates from the Explorer hook's published pointer file
    /// (`take_the_pointer_file` via
    /// `src/ui/preview_window/pin_install.rs::take_the_cold_pins_file`); box is measured at the
    /// cursor as the loop reads it; `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`
    /// builds/installs the window with no hover. Not a hover and not a listing pick: a run with
    /// `preview_enabled` off still answers the pin key for the file under the hand.
    /// WHY: fallback when no synthetic hover settles (kind unavailable, custom preset claims the
    /// file); see `PreviewMessage::Pin` and `take_up_a_cold_pin`.
    PinCold {
        path: PathBuf,
    },
    /// Pinned window's box changed (edge resize, maximize/restore, size reset, display change):
    /// lay the media out again for `content`.
    ///
    /// CONTRACT: same layout question as a hover with the box already answered; the preview loop's
    /// `PinBox` arm drops open volume/fps popups, relayouts pinned media
    /// (`PinRelayoutRoad::BoxChange`) and repaints. Producers push the box through
    /// `src/ui/preview_window/pin_bubble.rs::PIN_BOX_REQUEST`; `src/ui/preview_window/event_loop.rs`
    /// polls it into this message.
    PinBox(ScreenRegion),
    /// Explorer hook picked another file for a pin that is up (`Pin Mode → Update Preview`): show
    /// `path` in the existing pin window.
    ///
    /// CONTRACT: sent by `src/ui/preview_window/requests.rs::update_pinned_preview` (or the pin's
    /// own playlist via `show_pinned_file`) only when a pin is up anywhere, the path is not already
    /// showing and not in flight; `update_pinned_preview` also requires `pin_update_enabled()`.
    /// Loop keeps the newest pick, raises the pin if `Move to Top` is on, and swaps media into the
    /// pin's existing box with the new file fitted, keeping place/size; stale pick answers are
    /// matched against `pin_awaiting_box`.
    PinUpdate(PathBuf),
    /// A press landed on the listing behind a pin, before the shell resolves the picked file.
    ///
    /// CONTRACT: `window` is the listing frame the press was made in, not the foreground (the
    /// click's activation has not landed yet). Loop arms/raises the pin with the band held and
    /// starts `src/ui/preview_window/pin_lifecycle.rs::PinFrontOwed` on this frame so the listing
    /// activation cannot put the pin back behind; the pick lands as `PinUpdate`, a press naming no
    /// file is answered by `PinNoPick`. `Out of Focus → Close` is not handled here (the mouse
    /// hook's press count closes on tick). Sent by
    /// `src/ui/preview_window/requests.rs::press_pinned_preview` from
    /// `src/shell/explorer_hook/pin_watch.rs`.
    PinPress {
        window: isize,
    },
    /// A press read as a pick named no file (folder, unpreviewable file, row gap, toolbar): put
    /// the pin back behind the window the press was made in.
    ///
    /// CONTRACT: `window` is the listing frame (foreground may still be the old window until the
    /// click dispatches); loop ends the press's front debt/band hold and lowers the pin behind
    /// `window`. GOTCHA: a press on the desktop (`window` invalid or desktop) has no place to go
    /// behind; the pin keeps its place (never lowered under wallpaper). `Out of Focus → Close` is
    /// not handled here. Sent by `src/ui/preview_window/requests.rs::pin_press_was_not_a_pick` from
    /// `src/shell/explorer_hook/pin_watch.rs`.
    PinNoPick {
        window: isize,
    },
    /// Pin gate/mode or `Always on Top` setting changed: a standing pin must be re-evaluated.
    ///
    /// CONTRACT: if pinned, the loop clears `PIN_FRONT_OWED` when topmost is on or `Move to Top` is
    /// off; ends the pin (`Reason::SwitchedOff`) when `!pin_invocation_allowed()` and not
    /// detached; otherwise re-applies the `Always on Top` setting (`apply_pin_topmost_change`).
    /// A detached window spends the message without ending. Sent via
    /// `src/ui/preview_window/requests.rs::refresh_pin` (from `set_preview_mode`,
    /// `toggle_by_the_toggle_key`, and a detached pin's own
    /// `src/ui/preview_window/pin_lifecycle.rs::toggle_pin_always_on_top_from_the_pin`) and directly
    /// by `toggle_pin_always_on_top`.
    PinChanged,
    /// One of the tray's two `Volume` rows changed (`audio: false` = video/film, `true` =
    /// audio/sound).
    ///
    /// CONTRACT: handled on the preview loop by
    /// `src/ui/preview_window/pin_chrome_layout.rs::tray_volume_moved`: detached window ignored
    /// (own volume); a knob being dragged left alone; a pin playing that kind gets the new level
    /// moved/settled; a matching hover's ffplay mixer is updated; the other kind untouched. Sent
    /// by `publish_config_change` follow-ups in
    /// `src/shell/tray/commands/setters.rs::{set_video_volume, set_audio_volume}`, by
    /// `src/shell/tray/menus.rs` (hand-edited file level) and `src/main.rs::watch_the_configuration`.
    TrayVolume {
        audio: bool,
    },
    /// Tray `Text → Font Size` row picked; `percent` is sanitized (`sanitize_text_font_scale_percent`).
    ///
    /// CONTRACT: handled on the preview loop by
    /// `src/ui/preview_window/pointer.rs::redraw_pinned_page(hwnd, Some(percent))`: only a pinned
    /// text preview (`MediaData::text_state`) is re-rendered at the new size; the reader's own size
    /// on it is replaced, as at pin close. No-op when no pinned text page. A hover is rebuilt at the
    /// new configured size by the `Refresh` follow-up (`src/shell/tray/commands/setters.rs::set_text_font_scale`
    /// sends `TrayTextSize` then `Refresh`).
    TrayTextSize {
        percent: u32,
    },
    /// Tray wrote `config.ini` (or a hand edit was published): reload this process's copy now.
    ///
    /// CONTRACT: the preview loop reloads `CONFIG` from disk (`reload_config_for_event_loop`),
    /// refreshes key input (`src/shell/key_input.rs::refresh`), then calls
    /// `src/ui/preview_window/event_loop.rs::apply_config_reload_diff`: applies live diffs —
    /// volumes, text font scale (pinned page redraw), pin topmost, hover
    /// scale/metadata/presentation/language replay, pin info panel refresh. Settings read when a
    /// preview begins affect only the next preview; a render already up is not rebuilt except by
    /// these live diffs.
    /// ORDER: sent by `src/config/mod.rs::commit_config` before its follow-ups (via
    /// `publish_config_change`) and by `src/main.rs::watch_the_configuration` on a hand edit.
    /// `commit_config`/`watch_the_configuration` also wake viewer loops via `wake_config_watcher`,
    /// and each viewer loop checks `config_generation()` every tick; that is how a detached viewer
    /// (which no longer reads the tray's ring) hears of a change.
    /// WHY: without immediate reload, a hover arriving before the watcher's next look is laid out
    /// with the old value (e.g. the previous `Scaling` share).
    ConfigChanged,
    /// Clear the video probe geometry cache now, on the preview loop.
    ///
    /// CONTRACT: handled by `src/ui/preview_window/video_probe.rs::forget_video_geometry` (clears
    /// geometry cache and `VIDEO_STREAM_FACTS`). Sent by
    /// `src/shell/tray/commands/toggles.rs::toggle_video_subtitles`, because geometry probed while
    /// subtitles were wanted carries subtitle streams/sidecar facts a probe under the new answer
    /// would not; the next hover probes again. GOTCHA: engine-choice moves do NOT send this; they
    /// clear the cache at the next preview build via
    /// `src/ui/preview_window/video_hw.rs::latch_engines_for_the_preview` (`latch_engines` returns
    /// true).
    ForgetVideoGeometry,
    /// Keep only the subtitle extraction of `path`; `None` drops whichever extraction is running.
    ///
    /// CONTRACT: handled by `src/ui/preview_window/subtitle_files.rs::keep_extraction_for` ->
    /// `Slot::keep`: sets the `dropped` flag on the running extraction when its path differs (or
    /// `keep` is `None`); the extraction thread kills its child within its poll. `Some(path)` for
    /// the matching path keeps it. Sent by the tray's `Subtitles` switch
    /// (`src/shell/tray/commands/toggles.rs::toggle_video_subtitles`) with `None` to drop an
    /// extraction for a film no subtitle will be drawn from; hover show/hide also call the same
    /// function directly (`src/ui/preview_window/requests.rs`).
    KeepExtraction {
        path: Option<PathBuf>,
    },
    /// Render tier finished with a document page for a hover or pin wait: `ok = true` page in
    /// cache, `ok = false` no page / refused.
    ///
    /// CONTRACT: loop takes a pin-awaiting or cold wait by path first (`take_pin_engine_answer`,
    /// `answer_a_cold_wait`); otherwise `note_a_page_ready` holds it for the hover when no newer
    /// message is in hand. A hover is replayed only when `generation == current_generation` and the
    /// shown path matches (or the folded wait belongs to it); `ok = false` on a hovered wait ends
    /// the spinner/wait. A stale answer is ignored; the page stays in the engine cache subject to
    /// cache budget (`office_render::hover_ended`). Sent by
    /// `src/ui/preview_window/requests.rs::notify_office_render`.
    OfficeRenderReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
    /// Video geometry probe finished for a hover, pin wait, or cold wait.
    ///
    /// CONTRACT: loop takes a pin-awaiting box or cold wait by path first; otherwise holds
    /// `(path, generation)` only for the matching `video_probe` wait, and replays the hover when
    /// `generation == current_generation` and no newer message. An answer for a gone hover is
    /// dropped, but `src/ui/preview_window/video_probe.rs::probe_video_geometry` cached the
    /// geometry (or `Unmeasurable`) per path and file version, so the next hover is a lookup. Sent
    /// by `src/ui/preview_window/requests.rs::{spawn_video_probe, notify_video_probed}`.
    VideoProbed {
        path: PathBuf,
        generation: u64,
    },
    /// Off-thread measure of a file's box finished: `size = Some(box)` or `None` (reader has none).
    ///
    /// CONTRACT: the box is cached before this message by
    /// `src/ui/preview_window/hover_facts.rs::spawn_measure_probe` under path + file version +
    /// scope (`hold_box`). Loop takes a pin-awaiting or cold wait by path first; otherwise it
    /// matches the hover by `session.shown_path() == path` (no generation field): with no newer
    /// message in hand, `Some` replays the hover (`mark_measure_replay`) and `None` ends a pending
    /// hover wait as failed (`take_the_wait_as_failed`). An answer for a file no longer shown is ignored;
    /// the held box
    /// serves the next hover of that version, and a changed file version measures again. See
    /// `measured_off_the_tick`.
    MeasureProbed {
        path: PathBuf,
        size: Option<(u32, u32)>,
    },
    /// Pin planner answered a job (`src/ui/preview_window/pin_walk.rs::PinPlanned`): a walk
    /// (`Walk(PinStep)`) or the hand-off button's app name (`OpenWith`).
    ///
    /// CONTRACT: planner is `src/ui/preview_window/pin_walk.rs::spawn_pin_planner` (one job at a
    /// time, newest wins). A walk is answered whatever it found (unreadable folder and empty folder
    /// both yield a spent walk), so the arc comes down on landing rather than waiting out
    /// `pin_walk::PIN_JOB_GIVEUP` (see `answer_pin_job`). This is the only variant
    /// `SeamMessage::of_preview` rejects unconditionally, so it never crosses the ring; `send_preview`
    /// falls through to the local preview channel of the viewer that asked. Loop acts only while
    /// pinned and still on the walk's `from()` / the named path.
    PinAnswered(PinPlanned),
    /// Playlist band toggled or its shuffle changed: re-ask the pin's folder walk with step 0 so
    /// the new order/mode applies without moving the current file.
    ///
    /// CONTRACT: handled by `src/ui/preview_window/pin_walk.rs::ask_the_walk_again` (asks the
    /// planner anchored at the pinned path, step 0; walk stays on the current file; the answer
    /// updates the walk's playlist). Sent by `src/ui/preview_window/pin_playlist.rs::toggle` (band
    /// open/close narrows a sound walk to folder sounds or restores setting order) and
    /// `src/ui/preview_window/pin_menu.rs::toggle_pin_audio_shuffle` (when band open). WHY as a
    /// message: `pin_playlist::toggle` runs inside `with_pin` (holds `PIN_STATE`) and the ask
    /// re-locks it; `pin_menu::toggle_pin_audio_shuffle` is called from `card_menu_press` after
    /// the pin guard is dropped, so it may send without the lock.
    PinWalkAgain,
    /// Tray `Restore Pin Mode` row clicked: bring the pin back over everything and give it the
    /// keyboard, whatever state it is in.
    ///
    /// CONTRACT: handled by
    /// `src/ui/preview_window/pin_lifecycle.rs::restore_the_pin_from_the_tray`: collapsed bubble or
    /// taskbar stand-in -> `restore_pin(PinRestore::Pressed)`; up-but-behind or down -> show window,
    /// bring film back, place siblings, focus, raise if not topmost. Does not end the pin or change
    /// what it shows. WHY a message: the window, rank and caret belong to the preview thread; the
    /// tray menu row (`src/shell/tray/commands/restore.rs`) is not on it.
    PinRestore,
    /// Copied subtitle files for a film are ready in the cache (sent only when the one extraction
    /// pass produced a derived copy; a failed pass notifies nothing).
    ///
    /// CONTRACT: sent by `src/ui/preview_window/subtitle_files.rs` through
    /// `notify_video_subtitles_ready`; handled by
    /// `src/ui/preview_window/pin_playback.rs::reload_pinned_subtitles`. Only a pinned video on
    /// this path with a player up acts: an mpv player is handed the copy over its pipe (no
    /// relaunch); a player that cannot be told preloads the copy for its next relaunch. A hover is
    /// never restarted under the pointer; the next hover reads the copy (see
    /// `src/ui/preview_window/video_launch.rs::subtitle_filter`).
    VideoSubtitlesReady(PathBuf),
    /// ImageMagick engine finished with `path`: a picture is developed (`ok == true`) or refused
    /// (`ok == false`, remembered as refused for this file version).
    ///
    /// CONTRACT: loop first clears any measured box for `path` (`forget_box`), then takes a
    /// pin-awaiting box or cold wait by path (`take_pin_engine_answer`, `answer_a_cold_wait`);
    /// otherwise `note_a_page_ready` holds it for the hover when no newer message is in hand. Hover
    /// replay requires `generation == current_generation` and the shown path; a stale answer is
    /// ignored and the developed picture stays in the engine cache for a later hover. Sent from the
    /// engine thread by `src/ui/preview_window/requests.rs::notify_magick_ready`; query is
    /// `src/ui/preview_window/engine_render.rs::magick_render_is_due`.
    MagickReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
    /// PeaZip engine finished with `path`: the archive listing is ready (`ok == true`) or refused
    /// (`ok == false`, remembered as refused for this file version).
    ///
    /// CONTRACT: loop takes a pin-awaiting box or cold wait by path first; otherwise
    /// `note_a_page_ready` holds it for the hover when no newer message is in hand. Hover replay
    /// requires `generation == current_generation` and the shown path; a stale answer is ignored
    /// and the listing stays in the engine-owned cache keyed by the file, so the next hover is a
    /// read rather than a launch. Sent from the engine thread by
    /// `src/ui/preview_window/requests.rs::notify_peazip_ready`; query is
    /// `src/ui/preview_window/engine_render.rs::peazip_render_is_due`.
    PeazipReady {
        path: PathBuf,
        generation: u64,
        ok: bool,
    },
}

/// Run pid naming this run's seam objects: the tray's pid inside a viewer (set by
/// `join_the_seam_section`); `0` in the tray app and tests, where `the_run_pid()` falls back to
/// `GetCurrentProcessId`. Also read as "is a viewer" by `this_process_is_a_viewer`.
static THE_RUN: AtomicU32 = AtomicU32::new(0);

/// Pid this run's seam objects are named for: `THE_RUN` if set, else this process's own pid
/// (`GetCurrentProcessId`; tray app and tests).
fn the_run_pid() -> u32 {
    let run = THE_RUN.load(Ordering::Acquire);
    if run != 0 {
        return run;
    }

    // SAFETY: GetCurrentProcessId has no preconditions and dereferences nothing.
    unsafe { GetCurrentProcessId() }
}

/// NUL-terminated UTF-16 name of a run-scoped seam kernel object:
/// `Local\rust-hover-preview-seam-<pid><suffix>`.
///
/// CONTRACT: callers pass `as_ptr()` as `PCWSTR`. `Local\` scopes the name to the logon session;
/// including `the_run_pid()` keeps two runs from opening each other's section/events (kernel
/// object names are session-wide otherwise). A viewer uses the tray's pid (`THE_RUN` set in
/// `join_the_seam_section`) so it joins the tray's objects instead of creating its own.
/// GOTCHA: kernel objects live while any handle is open; `THE_SECTION_HANDLE` and the event
/// `Lazy` statics hold handles for the process lifetime, so a name vanishes only when all
/// processes of the run close theirs.
fn the_seam_name(suffix: &str) -> Vec<u16> {
    let pid = the_run_pid();
    format!("Local\\rust-hover-preview-seam-{pid}{suffix}")
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect()
}

/// Run-named manual-reset event `<run>-preview` signalled when a preview message is queued for
/// the loop.
///
/// CONTRACT: created with `CreateEventW(None, true, false, name)` (NUL-terminated UTF-16 name
/// from `the_seam_name`), initial unsignalled; returns null `HANDLE` if creation fails. Signalled
/// by `send_preview` after a ring push (carried or full) and by `send_preview_here` via
/// `wake_preview_loop`; `wait_preview_channel` waits on it with the message queue and resets it
/// after the wait. WHY: replaces 8 ms slice polling of the queue (idle `IDLE_WAIT_MS` wakeups),
/// answers a hover as it is sent, and keeps the arm-then-send race safe (manual-reset holds a
/// signal set before the wait). GOTCHA: a detached viewer must not wait on/reset this event (it
/// would eat the serving viewer's wake); it uses `this_viewers_wake_event` instead.
pub(crate) fn preview_channel_event() -> HANDLE {
    // Kept as isize rather than HANDLE (raw pointer, not `Sync`), same reason as
    // `src/ui/preview_window/ffplay_window.rs::NOACTIVATE_WAKE`; `Lazy` is shared across threads.
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-preview");
        // SAFETY: `name` is a live NUL-terminated UTF-16 buffer (`the_seam_name` appends 0);
        // manual-reset named event, no security descriptor, initial state false; nothing
        // dereferenced.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Per-viewer wake event name: `the_seam_name(&format!("-wake-{pid}"))` for viewer `pid`.
///
/// CONTRACT: created by that viewer (`this_viewers_wake_event` via `note_the_viewers_wake_event`)
/// and opened by name for signalling from another process (`wake_the_viewer_of`). WHY separate
/// from the run preview event: the run event belongs to the serving viewer; a detached window
/// waiting on it would reset a wake meant for the hovers (`wait_preview_channel`). Also lets the
/// tray wake a detached window's loop by owner pid when a pin key/command or config change is
/// counted into its block.
fn viewer_wake_event_name(pid: u32) -> Vec<u16> {
    the_seam_name(&format!("-wake-{pid}"))
}

/// This viewer process's own wake event (`-wake-<own pid>`), created once and kept alive.
///
/// CONTRACT: handle stored in the process-lifetime `Lazy<isize>`; `wake_preview_loop` signals it
/// when `detach::is_detached()`, and `wait_preview_channel` waits/resets it in that state; null
/// `HANDLE` if `CreateEventW` fails.
fn this_viewers_wake_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = viewer_wake_event_name(std::process::id());
        // SAFETY: `name` is a live NUL-terminated UTF-16 buffer; manual-reset named event, no
        // security descriptor, initial state false; nothing dereferenced.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Create this viewer's own wake event before anything can ask to wake it.
///
/// WHY: `wake_the_viewer_of` opens the name from the tray/hook side; a viewer that has not made
/// the event yet would be a name that opens nothing (see `wake_the_viewer_of`). Called in
/// `src/main.rs::run_a_viewer` before any thread that can be woken.
pub(crate) fn note_the_viewers_wake_event() {
    let _ = this_viewers_wake_event();
}

/// Wake the preview loop of the viewer that owns `block`, without a message; this process's own
/// block routes through `wake_preview_loop`.
///
/// CONTRACT: owner `0` or `CLAIMING_OWNER` -> no-op. owner == current pid -> `wake_preview_loop`
/// (run preview event, or own wake event when detached). Other pid -> `OpenEventW(EVENT_MODIFY_STATE)`
/// on `viewer_wake_event_name(owner)`, `SetEvent`, `CloseHandle` immediately; missing event is
/// ignored. Callers: `count_a_pin_press_in`, `note_a_pin_key_command`, `wake_config_watcher`.
/// WHY open/close each time: called from the tray-side low-level callback; only a foreign owner
/// opens a name, and a key press is hand-paced rather than loop-paced.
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
    // SAFETY: `name` is a live NUL-terminated UTF-16 buffer; opens an event of this run's own,
    // signals it, and closes the handle; nothing dereferenced.
    unsafe {
        if let Ok(event) = OpenEventW(EVENT_MODIFY_STATE, false, PCWSTR(name.as_ptr())) {
            let _ = SetEvent(event);
            let _ = CloseHandle(event);
        }
    }
}

/// Wake this process's preview loop without a message.
///
/// CONTRACT: `detach::is_detached()` -> `SetEvent(this_viewers_wake_event())`; otherwise
/// `SetEvent(preview_channel_event())`. Called by `send_preview_here` after enqueueing, by
/// `wake_the_viewer_of` for this process's own block, by hooks/timers counting wheel notches or
/// pin keys on a hook thread, and by run shutdown/config wakes (`src/main.rs`). A notch/press is
/// an atomic written on the hook thread and read
/// on the loop's next tick, so without this a loop waiting for a pin would not see it until
/// `STATIC_PIN_WAIT_MS` (50 ms, rounded up to the 15.6 ms system timer tick) ran out — uneven zoom
/// starts, and a middle click shorter than that wait lost. The event is manual-reset and
/// `wait_preview_channel` resets it after the wait rather than at the send.
/// GOTCHA: a detached viewer's event is its own (`this_viewers_wake_event`); the run preview
/// event belongs to the serving viewer (`the_preview_ring_was_left`).
pub(crate) fn wake_preview_loop() {
    if crate::app::detach::is_detached() {
        // SAFETY: process-owned wake event handle (null on creation failure fails harmlessly);
        // SetEvent only signals it; nothing dereferenced.
        unsafe {
            let _ = SetEvent(this_viewers_wake_event());
        }
        return;
    }
    // SAFETY: run-owned preview event handle (null on creation failure fails harmlessly);
    // SetEvent only signals it; nothing dereferenced.
    unsafe {
        let _ = SetEvent(preview_channel_event());
    }
}

/// Run-named manual-reset event `<run>-shutdown` set by the tray for graceful viewer shutdown.
///
/// CONTRACT: `request_shutdown` sets it; `src/main.rs::run_a_viewer`'s main loop waits on it
/// alongside the process-local exit event via `wait_for_the_viewer_exit`. Named for the run so
/// the tray's signal crosses process boundaries to every viewer without polling. Null `HANDLE`
/// if creation fails (`wait_for_the_viewer_exit` then falls back to a 25 ms poll).
fn preview_shutdown_event() -> HANDLE {
    // Kept as isize rather than HANDLE (raw pointer, not `Sync`), shared across threads, same
    // reason as `src/ui/preview_window/ffplay_window.rs::NOACTIVATE_WAKE`.
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-shutdown");
        // SAFETY: `name` is a live NUL-terminated UTF-16 buffer; manual-reset named event, no
        // security descriptor, initial state false; nothing dereferenced.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Process-local unnamed manual-reset event signalled when this process alone must end.
///
/// WHY process-local: `wake_the_viewer_exit` is called by a detached window ending itself
/// (`src/app/detach.rs::the_process_may_go`); signalling the run-named `preview_shutdown_event`
/// instead would also end the fresh serving viewer waiting on it.
fn viewer_exit_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        // SAFETY: unnamed manual-reset event owned by this process; no security descriptor;
        // nothing dereferenced.
        unsafe { CreateEventW(None, true, false, None) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Wake this process's viewer main thread because the process is ending (see
/// `src/app/detach.rs::the_process_may_go`, called by detached-window close and tray-exit watch).
pub(crate) fn wake_the_viewer_exit() {
    // SAFETY: process-owned event handle (null on failure fails harmlessly); SetEvent only signals
    // it; nothing dereferenced.
    unsafe {
        let _ = SetEvent(viewer_exit_event());
    }
}

/// Block the viewer main thread until the tray requests run shutdown or this process ends itself
/// (either event signalled).
///
/// CONTRACT: `WaitForMultipleObjects(&handles, false, u32::MAX)` (`bWaitAll = false`, infinite).
/// If either handle is null (creation failed), sleeps 25 ms and returns so the caller's loop can
/// recheck: a failed wait with a null handle returns immediately and would spin.
pub(crate) fn wait_for_the_viewer_exit() {
    let handles = [viewer_exit_event(), preview_shutdown_event()];
    if handles.iter().any(|handle| handle.0.is_null()) {
        // WHY: an event that could not be created is not one to wait on; a failed wait returns at
        // once, so the loop rechecking its condition would spin. Sleep a bounded slice instead.
        std::thread::sleep(std::time::Duration::from_millis(25));
        return;
    }

    // SAFETY: two owned event handles (process-local exit + run-named shutdown), waited on for
    // stop only; nothing dereferenced.
    unsafe {
        let _ = WaitForMultipleObjects(&handles, false, u32::MAX);
    }
}

/// Readiness event `<run>-up-<viewer>` that viewer process `viewer` signals once its preview loop
/// is running; the tray waits on it before making the rings the road.
///
/// CONTRACT: `CreateEventW(None, true, false, name)` (manual-reset, named per viewer pid via
/// `the_seam_name`); returns a null `HANDLE` on failure. Caller owns the handle: the tray's
/// `src/app/viewer.rs::wait_for_a_viewer` waits and closes it; the viewer's
/// `note_the_preview_loop_is_up` keeps its handle in a `Lazy` for process lifetime (closing it
/// would delete the name while the tray may still ask). First opener (while a handle stays open)
/// creates the object; later openers get the same object and its existing signal state.
/// WHY per-viewer: a run may have two viewers standing (detached pin window + fresh serving
/// viewer), so one run-wide manual-reset event could not say which answered. WHY readiness: a
/// spawned viewer that fails to join the section/start its loop must not make the tray publish
/// every hover into a dead ring; the tray falls back to drawing previews itself
/// (`src/app/viewer.rs::begin_the_viewer`).
pub(crate) fn preview_ready_event(viewer: u32) -> HANDLE {
    let name = the_seam_name(&format!("-up-{viewer}"));
    // SAFETY: `name` is a live NUL-terminated UTF-16 buffer; manual-reset named event, no security
    // descriptor, initial state false; nothing dereferenced.
    unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }.unwrap_or_default()
}

/// Signal that this process's preview loop is up: section joined, loop about to turn, and every
/// message the tray publishes from here on is read by this viewer (see `preview_ready_event`).
pub(crate) fn note_the_preview_loop_is_up() {
    // INVARIANT: handle kept for process lifetime in `READY`, never closed after signalling: a
    // dropped last handle deletes the name, and a tray asking later would create a fresh
    // unsignalled event and read its own silence as a viewer that never came up (see
    // `preview_ready_event`).
    static READY: Lazy<isize> = Lazy::new(|| preview_ready_event(std::process::id()).0 as isize);

    // SAFETY: process-owned event handle (null on creation failure fails harmlessly), SetEvent
    // only signals it; nothing dereferenced.
    unsafe {
        let _ = SetEvent(HANDLE(*READY as *mut core::ffi::c_void));
    }

    // TRACE: under `RHP_SEAM_TRACE` log readiness once. In a two-process run only the viewer's
    // loop reaches here with `the_rings_carry_messages()` true (the fallback tray preview thread
    // has rings false), so the line reports whether the process that was to draw previews stood.
    if the_rings_carry_messages() && std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: the viewer is up, its preview loop running");
    }
}

/// Whether messages cross the seam rings instead of per-process channels (both directions).
///
/// CONTRACT: set once at startup via `carry_messages_in_the_rings` and never cleared: the tray
/// sets it after `src/app/viewer.rs::begin_the_viewer` answered (two-process run), and a viewer
/// sets it in `src/main.rs::run_a_viewer` after joining the section. A run that draws its own
/// previews (single-process fallback) leaves it false for life. Read with `Acquire` on every
/// send/wait.
static THE_RINGS_CARRY_MESSAGES: AtomicBool = AtomicBool::new(false);

/// Make the seam rings the message road in both directions from here on (see
/// `THE_RINGS_CARRY_MESSAGES`); called once per process at startup.
pub(crate) fn carry_messages_in_the_rings() {
    THE_RINGS_CARRY_MESSAGES.store(true, Ordering::Release);
}

fn the_rings_carry_messages() -> bool {
    THE_RINGS_CARRY_MESSAGES.load(Ordering::Acquire)
}

/// Whether this run's messages cross the rings at all (the road taken at startup; see
/// `THE_RINGS_CARRY_MESSAGES`). `src/app/viewer.rs::another_viewer_is_owed` uses it to refuse
/// starting a viewer in a single-process run (no ring to read, no viewer owed).
pub(crate) fn the_rings_are_the_road() -> bool {
    the_rings_carry_messages()
}

/// Whether this process reads and writes the run's preview ring right now: rings are the road and
/// this process has not detached.
///
/// CONTRACT: `the_rings_carry_messages() && !detach::is_detached()`. A detached viewer leaves the
/// ring (every hover the ring carries then belongs to the replacement serving viewer); its own
/// messages go through its local channel (`send_preview_here`) and it neither pops nor pushes the
/// ring (see `src/app/detach.rs`).
fn the_preview_ring_is_ours() -> bool {
    the_rings_carry_messages() && !crate::app::detach::is_detached()
}

/// Whether this process is a detached viewer that left the run's rings: rings are the road and
/// `detach::is_detached()` (see `the_preview_ring_is_ours`; used by `wait_preview_channel` to wait
/// on `this_viewers_wake_event` instead of the serving viewer's preview event).
fn the_preview_ring_was_left() -> bool {
    the_rings_carry_messages() && crate::app::detach::is_detached()
}

/// Whether `message` is a preview only a drawing viewer can answer: `Show`, `ShowKeyboard`, or
/// `Pin { .. }`. Used by `send_preview` (ring path) to call
/// `src/app/viewer.rs::make_sure_a_viewer_is_standing` before pushing, so a show is not queued
/// into a ring with no viewer there to draw it.
fn a_show(message: &PreviewMessage) -> bool {
    matches!(
        message,
        PreviewMessage::Show(..) | PreviewMessage::ShowKeyboard(..) | PreviewMessage::Pin { .. }
    )
}

/// Send a preview message to the preview loop and wake it (never blocks).
///
/// ORDER/CONTRACT: when `the_preview_ring_is_ours()`: if `a_show` calls
/// `src/app/viewer.rs::make_sure_a_viewer_is_standing`; then `SeamMessage::of_preview` encodes
/// and `preview_ring.push` tries the ring. Ring full (`push` false, traced by `SeamRing::push`)
/// retries `send_preview_here` (local loop keeps the message after ring-held ones; tray has no
/// local loop so it is lost after the trace). Either way it then signals
/// `preview_channel_event` and returns. `of_preview` returning `None` (always for `PinAnswered`;
/// also a text longer than `SEAM_TEXT_UNITS` via `with_text`) skips the ring and falls through to
/// `send_preview_here`; if that fails, `note_a_name_a_slot_could_not_carry` traces the loss.
/// When the ring is not ours (single-process fallback or detached viewer), goes straight to
/// `send_preview_here`.
pub(crate) fn send_preview(message: PreviewMessage) {
    if the_preview_ring_is_ours() {
        // WHY: respawn a missing/detached serving viewer before queueing a show, so the message is
        // not pushed into a ring nobody reads (`src/app/viewer.rs::make_sure_a_viewer_is_standing`).
        if a_show(&message) {
            crate::app::viewer::make_sure_a_viewer_is_standing();
        }

        // CONTRACT: `push` false = ring full (`push` already traced); retry on this process's own
        // channel via `send_preview_here` (viewer/fallback keeps it after ring messages; tray has
        // no local loop so it is lost after the trace). `of_preview` None skips the ring and falls
        // through to the same local-channel attempt at the function's end.
        if let Some(slot) = SeamMessage::of_preview(&message) {
            let carried = the_run_facts().preview_ring.push(slot, "preview");

            // TRACE: under `RHP_SEAM_TRACE`, one line per message pushed into the preview ring;
            // read against `next_preview_message`'s "loop took" line. Text says "from the tray",
            // but viewer-side answers (`MeasureProbed`, etc.) also push through here. Hover pace,
            // not tick pace.
            if carried && std::env::var_os("RHP_SEAM_TRACE").is_some() {
                eprintln!("seam: the ring took a message from the tray");
            }

            // GOTCHA: never wait on a full ring: this is called from Explorer hook callbacks
            // (`SeamRing`). A sender with a local loop (viewer/fallback) retries on its own channel
            // via `send_preview_here`, ordered after messages the ring already holds; the tray has
            // no local loop, so its message is lost after `push`'s drop trace.
            if !carried {
                send_preview_here(message);
            }

            // SAFETY: run-owned preview event handle (null on creation failure fails harmlessly),
            // SetEvent only signals it; nothing dereferenced.
            // Signalled whether or not `push` succeeded: a woken reader drains what the ring has,
            // freeing slots for the next sender.
            unsafe {
                let _ = SetEvent(preview_channel_event());
            }
            return;
        }

        // CONTRACT: no-slot path (reached when `of_preview` returns `None`). Only variant
        // `of_preview` rejects unconditionally is `PreviewMessage::PinAnswered` (playlist + spawner
        // does not fit a slot); long paths also return `None` via `with_text`. The planner is a
        // thread in the process that owns the pin and the loop acting on the answer is that same
        // process's, so the local channel is the road (`next_preview_message` polls ring then
        // channel). Dropping it would leave every pin `Next`/`Previous` unanswered until
        // `src/ui/preview_window/pin_walk.rs::PIN_JOB_GIVEUP` and the pin would never show the file
        // it stepped onto.
    }

    // CONTRACT: local-channel fallback for a message the ring did not carry (ring not ours, or
    // `of_preview` returned None). Failure (`send_preview_here` false: no local loop or send failed)
    // is a lost message; in production the typical case is a path longer than `SEAM_TEXT_UNITS`
    // from the tray, which has no loop (`with_text`, `SeamMessage::of_preview`); traced by
    // `note_a_name_a_slot_could_not_carry`.
    if !send_preview_here(message) {
        note_a_name_a_slot_could_not_carry();
    }
}

/// Send `message` on this process's local preview channel (`PREVIEW_SENDER`) and wake the local
/// preview loop; answers whether a local loop will read it.
///
/// CONTRACT: returns false when `PREVIEW_SENDER` is poisoned or `None` (two-process tray has no
/// local loop), or when `tx.send` fails (receiver dropped). On success calls `wake_preview_loop()`
/// and returns true. Used by single-process fallback, a detached viewer, ring-full retry, and
/// no-slot fallback (see `send_preview`, `next_preview_message`).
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

    // ORDER: send before `wake_preview_loop`, so a waiter woken by the event is guaranteed to find
    // the message already in the channel.
    wake_preview_loop();
    true
}

/// This process's local preview-loop sender, `Some(tx)` once
/// `src/ui/preview_window/event_loop.rs::run_preview_window` has created its channel; `None` in
/// a tray with no local preview thread. `send_preview_here` reads it; tests swap it under the
/// mutex.
pub(crate) static PREVIEW_SENDER: Lazy<Mutex<Option<Sender<PreviewMessage>>>> =
    Lazy::new(|| Mutex::new(None));

/// Next preview message, if any: prefers the run ring when `the_preview_ring_is_ours`, then this
/// process's local channel (`rx.try_recv`), which is also the only road for a detached viewer or
/// single-process fallback, and where no-slot/ring-full messages are delivered.
///
/// CONTRACT: non-blocking; ring messages are returned before local-channel messages. The only
/// three readers are the loop's drain (`src/ui/preview_window/event_loop.rs`), the drag carry
/// (`src/ui/preview_window/pin_drag.rs::Carry::drain`) and `wait_preview_channel`; all ask the
/// same `Receiver`, so callers cannot tell which road answered (see `send_preview`).
pub(crate) fn next_preview_message(rx: &Receiver<PreviewMessage>) -> Option<PreviewMessage> {
    if the_preview_ring_is_ours() {
        let message = the_run_facts()
            .preview_ring
            .pop()
            .and_then(|slot| slot.as_preview());

        // TRACE: under `RHP_SEAM_TRACE`, one line per message popped from the preview ring;
        // compare against `send_preview`'s "ring took" line to find a sent-but-never-taken hover.
        // Only runs when a message exists (an idle wait pays only `is_some` checks, no env lookup).
        if message.is_some() && std::env::var_os("RHP_SEAM_TRACE").is_some() {
            eprintln!("seam: the loop took a message off the preview ring");
        }

        if message.is_some() {
            return message;
        }

        // Ring empty (or a slot `as_preview` could not decode): try this process's own channel,
        // which carries no-slot answers (`PinAnswered`) and ring-full retries (`send_preview`).
        // Ring first, then channel fixes drain order for what both roads carry.
        return rx.try_recv().ok();
    }

    rx.try_recv().ok()
}

/// Wait up to `wait_ms` for a preview message or window input; returns `Some(message)` if one is
/// waiting, else `None` (timeout, wake with no message, or input queued).
///
/// CONTRACT: polls `next_preview_message(rx)` first, then waits via `MsgWaitForMultipleObjectsEx`
/// on one event plus this thread's message queue (`QS_ALLINPUT`, `MWMO_INPUTAVAILABLE`), resets
/// the event after the wait, polls `next_preview_message(rx)` again, then
/// `PeekMessageW(PM_NOREMOVE)`: queued input returns `None` at once so the loop pumps it on the
/// next turn (e.g. a resize `WM_MOUSEMOVE` left by the loop's capped pump).
/// WHY manual-reset reset-after-wait: `send_preview` signals after enqueueing; a message sent
/// between the pre-wait poll and the wait leaves the event set, so the wait returns at once
/// rather than sleeping through a queued message. Resetting at send instead would lose a wake.
/// GOTCHA: a detached viewer (`the_preview_ring_was_left`) waits on/resets its own
/// `this_viewers_wake_event` instead of the run preview event, which belongs to the serving
/// viewer.
pub(crate) fn wait_preview_channel(
    rx: &Receiver<PreviewMessage>,
    wait_ms: u64,
) -> Option<PreviewMessage> {
    // Poll before arming the wait: a message already queued returns without waiting.
    if let Some(message) = next_preview_message(rx) {
        return Some(message);
    }

    let event = preview_channel_event();
    let handles = [event];
    if the_preview_ring_was_left() {
        // ORDER: detached viewer waits on its own wake event (`this_viewers_wake_event`) and
        // resets it after the wait; waiting on/resetting the run preview event would steal a wake
        // meant for the serving viewer that replaced it. Its local channel is still polled below.
        let wake = this_viewers_wake_event();
        let handles = [wake];
        // SAFETY: process-owned wake event plus this thread's message queue, bounded wait; nothing
        // dereferenced.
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
        // SAFETY: run-owned preview event plus this thread's message queue, bounded wait, reset
        // after the wait; nothing dereferenced.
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

    // Woken by input, message, or timeout: the channel is always polled non-blocking, never
    // blocked on. Input queued is left for the loop's pump; a queued move returns `None` below so
    // the loop goes round and dispatches it.
    if let Some(message) = next_preview_message(rx) {
        return Some(message);
    }

    // GOTCHA: a queued window message returns `None` without consuming it, so the caller loops
    // immediately and its pump dispatches the move; never sleep out the tick with input waiting.
    let mut msg = MSG::default();
    // SAFETY: `PM_NOREMOVE` only peeks this thread's queue into the local `MSG`; no pointer escapes.
    unsafe {
        if PeekMessageW(&mut msg, None, 0, 0, PM_NOREMOVE).as_bool() {
            return None;
        }
    }

    None
}

/// Signed wheel delta handed to a scrollable text preview.
///
/// UNIT: raw `WM_MOUSEWHEEL` delta (`mouseData >> 16`; 120 = one notch, precision wheels send
/// sub-notch values); positive = wheel up (toward the document start).
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `TEXT_SCROLL_REGION`
/// while `Ctrl` is up (`Ctrl` down feeds `PIN_TEXT_SIZE_DELTA`) and `preview_takes_the_wheel(block)`
/// holds; drained once by `take_text_scroll_delta` (`swap(0)`).
pub(crate) static TEXT_SCROLL_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.text_scroll_delta);

/// Signed wheel delta handed to a pinned zoomable picture
/// (`src/ui/preview_window/media_types.rs::MediaType::is_zoomable_picture`).
///
/// UNIT: raw wheel delta, 120 = one notch, positive = up = zoom in; sub-notch values kept as a
/// fraction by the reader.
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `PIN_ZOOM_REGION` and
/// when `preview_takes_the_wheel(block)` holds; drained once by `take_pin_zoom_delta`.
pub(crate) static PIN_ZOOM_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_zoom_delta);

/// Signed wheel delta handed to a pin's volume control.
///
/// UNIT: raw wheel delta, 120 = one notch, positive = up = louder; sub-notch values kept. One notch
/// is `VOLUME_WHEEL_STEP` (5) percent (`WHEEL_LEVEL_UNITS_PER_PERCENT` = 24 units per percent).
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `PIN_VOLUME_REGION` (open
/// popup panel plus its button, or the button alone) when `preview_takes_the_wheel(block)` holds;
/// drained once by `take_pin_volume_delta`.
pub(crate) static PIN_VOLUME_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_volume_delta);

/// Signed wheel delta handed to a pin's pace (FPS) control.
///
/// UNIT: raw wheel delta, 120 = one notch = one frame/s (`WHEEL_FPS_UNITS_PER_FRAME`); positive = up
/// = faster.
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `PIN_FPS_REGION` (open
/// popup panel unioned with its button, or the button alone) when `preview_takes_the_wheel(block)`
/// holds; drained once by `take_pin_fps_delta`.
pub(crate) static PIN_FPS_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_fps_delta);

/// Signed wheel delta handed to a pinned page's own text size.
///
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `TEXT_SCROLL_REGION`
/// with `Ctrl` held, or over `TEXT_SIZE_REGION` (a pinned page with no scroll) with `Ctrl` held,
/// and when `preview_takes_the_wheel(block)` holds; positive = up = larger. Drained once by
/// `take_text_size_delta`; only `signum()` is used (see
/// `src/ui/preview_window/pointer.rs::text_size_after_notches`).
pub(crate) static PIN_TEXT_SIZE_DELTA: Fact<AtomicI32> =
    Fact::of(|facts| &facts.pin_text_size_delta);

/// Signed wheel delta handed to the playlist band under a pinned sound's card.
///
/// UNIT: raw wheel delta, 120 = one notch, positive = up = toward the band's first row.
/// CONTRACT: added by `src/shell/wheel_input.rs::wheel_hook_proc` only over `PIN_PLAYLIST_BAND` when
/// `preview_takes_the_wheel(block)` holds; drained once by `take_pin_playlist_delta` ->
/// `src/ui/preview_window/pin_playlist.rs::step_the_notches`.
pub(crate) static PIN_PLAYLIST_DELTA: Fact<AtomicI32> = Fact::of(|facts| &facts.pin_playlist_delta);

/// Per-block: whether the preview surface on screen is the one the pointer stands on, published by
/// the preview loop once a tick (`src/ui/preview_window/event_loop.rs::publish_current_preview_hover`).
///
/// WHY: makes a raised pin scrollable without a click. `src/shell/key_input.rs::pin_owns_foreground`
/// is false while the keyboard stays in the listing behind a non-topmost pin; a
/// `Pin Mode → Update Preview → Move to Top` raise keeps focus in the listing, and
/// `src/shell/wheel_input.rs::preview_takes_the_wheel` also accepts `the_pointer_is_on(block)`.
/// GOTCHA: published rather than asked from the hook because a `WH_MOUSE_LL` callback may not walk
/// the desktop (same road as `publish_pin_key_owner`); staleness is at most one tick, and the wheel
/// is turned by a hand that has stopped moving.
pub(crate) static PREVIEW_UNDER_POINTER: Fact<AtomicU32> =
    Fact::of(|facts| &facts.preview_under_pointer);

/// Publish the serving block's `PREVIEW_UNDER_POINTER` (Release); caller is the preview loop's
/// tick (`src/ui/preview_window/event_loop.rs::publish_current_preview_hover`).
pub(crate) fn publish_preview_under_the_pointer(under: bool) {
    PREVIEW_UNDER_POINTER.store(u32::from(under), Ordering::Release);
}

/// Drain `TEXT_SCROLL_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch, up positive; the caller negates the notches to scroll toward
/// the document start and carries sub-notch residue (`src/ui/preview_window/event_loop.rs`).
pub(crate) fn take_text_scroll_delta() -> i32 {
    TEXT_SCROLL_DELTA.swap(0, Ordering::AcqRel)
}

/// Drain `PIN_TEXT_SIZE_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch, positive = up = larger; the caller uses `signum()` only
/// (`src/ui/preview_window/event_loop.rs` -> `step_pinned_text_size`).
pub(crate) fn take_text_size_delta() -> i32 {
    PIN_TEXT_SIZE_DELTA.swap(0, Ordering::AcqRel)
}

/// Drain `PIN_ZOOM_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch, positive = zoom in; caller divides by `WHEEL_DELTA` as `f32`
/// (`src/ui/preview_window/event_loop.rs` -> `aim_pin_zoom`), keeping sub-notch values.
pub(crate) fn take_pin_zoom_delta() -> i32 {
    PIN_ZOOM_DELTA.swap(0, Ordering::AcqRel)
}

/// Drain `PIN_PLAYLIST_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch, positive = up = toward the band's first row.
pub(crate) fn take_pin_playlist_delta() -> i32 {
    PIN_PLAYLIST_DELTA.swap(0, Ordering::AcqRel)
}

/// Process-local monotonic count of desktop presses (left/right button) that landed on something
/// other than this app's windows; incremented from the low-level mouse hook (`note_a_press_elsewhere`).
///
/// WHY: a pin takes no activation, so a click elsewhere never arrives as a window message. Readers
/// compare this count with their own last-seen value: out-of-focus close
/// (`src/ui/preview_window/event_loop.rs`, and
/// `src/ui/preview_window/pin_lifecycle.rs::a_press_elsewhere_closes_the_pin`), blurring the playlist
/// search field (`src/ui/preview_window/pin_playlist.rs::the_tick_is_owed_a_repaint`), and the pin
/// take-up snapshot (`src/ui/preview_window/pin_window.rs::pin_presses_at_take_up`).
/// GOTCHA: plain `AtomicU64`, not a `Fact`/`RunFact` — the wheel hook that writes it runs in the
/// viewer process (tray in fallback mode), the same process as the preview loop that reads it.
static PRESSES_ELSEWHERE: AtomicU64 = AtomicU64::new(0);

/// Increment `PRESSES_ELSEWHERE`; called by `src/shell/wheel_input.rs::note_a_press_on` for a press
/// not on this app's window, or over the pin's box while another window covers it.
///
/// GOTCHA: runs inside the `WH_MOUSE_LL` callback (`WM_LBUTTONDOWN`/`WM_RBUTTONDOWN`) — one atomic,
/// no lock, allocation or wait.
pub(crate) fn note_a_press_elsewhere() {
    PRESSES_ELSEWHERE.fetch_add(1, Ordering::AcqRel);
}

/// Current `PRESSES_ELSEWHERE` count (Acquire; monotonic until `u64` wrap).
pub(crate) fn presses_elsewhere() -> u64 {
    PRESSES_ELSEWHERE.load(Ordering::Acquire)
}

/// Drain `PIN_VOLUME_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch, positive = up = louder; sub-notch values kept (one wheel unit
/// is 1/24 percent, see `WHEEL_LEVEL_UNITS_PER_PERCENT`).
pub(crate) fn take_pin_volume_delta() -> i32 {
    PIN_VOLUME_DELTA.swap(0, Ordering::AcqRel)
}

/// Drain `PIN_FPS_DELTA` (`swap(0)`) and return the raw wheel delta since the previous call.
///
/// CONTRACT: signed, 120 = one notch = one frame/s (`WHEEL_FPS_UNITS_PER_FRAME`), positive = faster.
pub(crate) fn take_pin_fps_delta() -> i32 {
    PIN_FPS_DELTA.swap(0, Ordering::AcqRel)
}

/// Whether `PIN_FPS_DELTA` is non-zero (a pace notch not yet drained); read by
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_fps_is_moving` so the preview loop keeps its
/// frame cadence while a wheel turns the pace.
pub(crate) fn pin_fps_delta_pending() -> bool {
    PIN_FPS_DELTA.load(Ordering::Acquire) != 0
}

/// Whether `PIN_VOLUME_DELTA` is non-zero (a volume notch not yet drained); read by
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_volume_is_moving` so the preview loop keeps its
/// frame cadence while a wheel turns the volume.
pub(crate) fn pin_volume_delta_pending() -> bool {
    PIN_VOLUME_DELTA.load(Ordering::Acquire) != 0
}

/// Per-block HWND values (`u64`, `0` = none) a standing pin answers keys for: `PIN_KEYS_OWNER` is
/// the pin's own window (the activated window); `PIN_KEYS_VIDEO` is the player's own window when a
/// film pin is drawn by it.
///
/// CONTRACT: published together each tick by `publish_pin_key_owner`
/// (`src/ui/preview_window/event_loop.rs`); read lock-free by `the_windows_of_the_pin` and
/// `the_pin_of_the_window` from `WH_KEYBOARD_LL` callbacks (`src/shell/key_input.rs`).
/// GOTCHA: the callback runs on every keystroke and Windows drops slow hooks
/// (`LowLevelHooksTimeout`); it may not take a lock or walk the desktop, hence two atomics.
pub(crate) static PIN_KEYS_OWNER: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_keys_owner);
pub(crate) static PIN_KEYS_VIDEO: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_keys_video);

/// Per-block: whether the standing pin is `Pin Mode → Always on Top` (`false` when no pin is up).
///
/// CONTRACT: published each tick by `publish_pin_always_on_top` beside `PIN_KEYS_OWNER`; read by
/// `src/shell/key_input.rs::pin_owns_foreground` (called from
/// `src/shell/wheel_input.rs::preview_takes_the_wheel`) so a topmost pin takes the wheel regardless
/// of foreground.
pub(crate) static PIN_KEYS_TOPMOST: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_keys_topmost);

/// Publish the serving block's `PIN_KEYS_OWNER`/`PIN_KEYS_VIDEO`; `(0, 0)` = no pin up.
///
/// CONTRACT: called each tick by `src/ui/preview_window/event_loop.rs`: `owner` is `pinned_window()`
/// when pinned else `0`; `video` is the film's own window
/// (`src/ui/preview_window/pin_film_host.rs::the_films_own_window`) or `VIDEO_HWND` when
/// `owner != 0`, else `0`. Release stores; readers use Acquire.
pub(crate) fn publish_pin_key_owner(owner: u64, video: u64) {
    PIN_KEYS_OWNER.store(owner, Ordering::Release);
    PIN_KEYS_VIDEO.store(video, Ordering::Release);
}

/// The `(owner, video)` HWND values `block` last published; `(0, 0)` where that block has no pin up.
///
/// CONTRACT: Acquire loads of `PIN_KEYS_OWNER`/`PIN_KEYS_VIDEO` in `block`. Used by
/// `src/shell/key_input.rs::pin_owns_foreground`, and by `the_pin_of_the_window`, which scans every
/// live block (`asked_blocks()`) because a pin window belongs to whichever block published its HWND.
pub(crate) fn the_windows_of_the_pin(block: &'static ViewerFacts) -> (u64, u64) {
    (
        PIN_KEYS_OWNER.in_block(block).load(Ordering::Acquire),
        PIN_KEYS_VIDEO.in_block(block).load(Ordering::Acquire),
    )
}

/// Whether `block`'s pin stands above every other window (Acquire load of `PIN_KEYS_TOPMOST`).
pub(crate) fn the_pin_stands_over_everything(block: &'static ViewerFacts) -> bool {
    PIN_KEYS_TOPMOST.in_block(block).load(Ordering::Acquire)
}

/// The first live block whose published `PIN_KEYS_OWNER` or `PIN_KEYS_VIDEO` equals `foreground`, or
/// `None` for `0`/no match.
///
/// INVARIANT: a pin HWND belongs to exactly one viewer block, so at most one block matches; the scan
/// (`asked_blocks()`) returns the first in block order. Match rule: `owner != 0 && (foreground == owner
/// || (video != 0 && foreground == video))` — same as `src/shell/key_input.rs::pin_owns_caret`.
pub(crate) fn the_pin_of_the_window(foreground: u64) -> Option<&'static ViewerFacts> {
    if foreground == 0 {
        return None;
    }

    asked_blocks().iter().flatten().copied().find(|block| {
        let (owner, video) = the_windows_of_the_pin(block);
        owner != 0 && (foreground == owner || (video != 0 && foreground == video))
    })
}

/// Whether `block`'s pin has a find bar up (Acquire load of `PIN_FIND_BAR_UP.in_block(block)`).
pub(crate) fn the_find_bar_is_up(block: &'static ViewerFacts) -> bool {
    PIN_FIND_BAR_UP.in_block(block).load(Ordering::Acquire)
}

/// Whether the pointer stands on the surface `block`'s viewer drew
/// (`PREVIEW_UNDER_POINTER.in_block(block) != 0`).
///
/// INVARIANT: one block's answer, not the run's — a detached window keeps its own answer, and the
/// viewer that took the ring over is not where the pointer is. Caller:
/// `src/shell/wheel_input.rs::preview_takes_the_wheel`.
pub(crate) fn the_pointer_is_on(block: &'static ViewerFacts) -> bool {
    PREVIEW_UNDER_POINTER
        .in_block(block)
        .load(Ordering::Acquire)
        != 0
}

/// Publish the serving block's `PIN_KEYS_TOPMOST` (`false` when no pin is up).
///
/// CONTRACT: called each tick by `src/ui/preview_window/event_loop.rs` as
/// `pin_keys_owner != 0 && pin_always_on_top()`; read lock-free by
/// `src/shell/key_input.rs::pin_owns_foreground` inside the wheel hook (`WH_MOUSE_LL`).
/// GOTCHA: `false` for `no pin` must not be read as `behind` — `pin_owns_foreground` answers `true`
/// for `owner == 0` (a hover preview stands in front of everything) before consulting this fact.
pub(crate) fn publish_pin_always_on_top(always_on_top: bool) {
    PIN_KEYS_TOPMOST.store(always_on_top, Ordering::Release);
}

/// Per-block: whether the standing pin is shown the file the listing picks (`Pin Mode → Update Preview`).
///
/// CONTRACT: published each tick by `publish_the_pin_follows_the_listing` from
/// `src/ui/preview_window/pin_lifecycle.rs::a_pin_follows_the_listings_picks` (`pin_up && updates &&
/// !detached`; `Move to Top` is not consulted). Read lock-free by the press road
/// (`src/shell/explorer_hook/window_state.rs::the_pick_road_answers`, `a_press_puts_us_behind`),
/// the selection hook (`src/shell/explorer_hook/selection_events.rs`), and detach
/// (`src/ui/preview_window/pin_detach.rs`).
/// WHY: a press in the listing behind a following pin is a pick whose `PreviewMessage::PinUpdate` raise
/// is the answer; lowering the pin first flashes Explorer over it until the pick resolves. A pin that
/// follows nothing goes behind on that press as before (`src/shell/wheel_input.rs::note_a_press`).
/// GOTCHA: `false` when no pin is up (same as a pin that follows nothing).
pub(crate) static PIN_FOLLOWS_THE_LISTING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_follows_the_listing);

/// Publish the serving block's `PIN_FOLLOWS_THE_LISTING` (Release); caller is
/// `src/ui/preview_window/event_loop.rs` each tick, from `pin_lifecycle::a_pin_follows_the_listings_picks`.
pub(crate) fn publish_the_pin_follows_the_listing(follows: bool) {
    PIN_FOLLOWS_THE_LISTING.store(follows, Ordering::Release);
}

/// Acquire load of the serving block's `PIN_FOLLOWS_THE_LISTING`; lock-free (called from hook callbacks).
pub(crate) fn the_pin_follows_the_listing() -> bool {
    PIN_FOLLOWS_THE_LISTING.load(Ordering::Acquire)
}

/// Per-block: whether a supported listing in front has an item of its file view focused (not its
/// navigation pane, address bar, search box, toolbar, title bar, empty view, or another program's press).
///
/// CONTRACT: published every tick by `publish_pin_listing_item_focused` from
/// `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::listing_item_focused` (`focused_listing_item
/// && !press_on_no_item`); false when no pin is up, previews are held back, or `Update Preview` is off.
/// Read by `src/ui/preview_window/event_loop.rs` into
/// `src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin` for
/// `Pin Mode → Shortcuts → In-Focus Only`.
pub(crate) static PIN_LISTING_ITEM_FOCUSED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_listing_item_focused);

/// Publish the serving block's `PIN_LISTING_ITEM_FOCUSED` (Release); called from
/// `src/shell/explorer_hook/main_loop.rs` each tick.
pub(crate) fn publish_pin_listing_item_focused(focused: bool) {
    PIN_LISTING_ITEM_FOCUSED.store(focused, Ordering::Release);
}

/// Acquire load of the serving block's `PIN_LISTING_ITEM_FOCUSED`.
pub(crate) fn the_pin_listing_item_focused() -> bool {
    PIN_LISTING_ITEM_FOCUSED.load(Ordering::Acquire)
}

/// Per-block counters, one `AtomicU32` per command index `0..PIN_COMMAND_COUNT` (rows of
/// `PIN_KEY_COMMANDS`, plus index 13 = `PIN_COMMAND_PIN_KEY`); drained by `take_pin_key_presses`.
static PIN_KEY_PRESSES: Fact<[AtomicU32; PIN_COMMAND_COUNT]> =
    Fact::of(|facts| &facts.pin_key_presses);

/// Per-block counters for the Win chords the hook swallows: `0` minimize, `1`/`2` move the window to
/// the display on the left/right (`PIN_WIN_CHORD_COUNT` = 3). Counted by
/// `src/shell/key_input.rs::PinWinChord::counted`, decoded by
/// `src/ui/preview_window/window_proc.rs::hook_pin_win_chord`.
static PIN_WIN_CHORDS: Fact<[AtomicU32; PIN_WIN_CHORD_COUNT]> =
    Fact::of(|facts| &facts.pin_win_chords);

/// Drain the serving block's `PIN_WIN_CHORDS` (swap each counter to 0) into one chord index per
/// press, ascending index; mirror of `take_pin_key_presses` for the Win/Shell chords.
///
/// CONTRACT: drained on the same tick as `take_pin_key_presses` (`src/ui/preview_window/event_loop.rs`);
/// each index is decoded by `src/ui/preview_window/window_proc.rs::hook_pin_win_chord` and queued
/// through `ask_pin` like a caption-button press. Per-chord counters preserve multiplicity, not
/// inter-chord arrival order.
pub(crate) fn take_pin_win_chords() -> Vec<u8> {
    PIN_WIN_CHORDS
        .iter()
        .enumerate()
        .flat_map(|(chord, count)| {
            std::iter::repeat_n(chord as u8, count.swap(0, Ordering::AcqRel) as usize)
        })
        .collect()
}

/// Increment `block`'s `PIN_WIN_CHORDS[chord]` and wake that viewer loop (`wake_the_viewer_of`);
/// out-of-range `chord` is ignored.
///
/// CONTRACT: `block` must be the pin block from `the_pin_of_the_window` for the caret's window
/// (`src/shell/key_input.rs`), so the chord reaches the viewer that owns that pin window.
pub(crate) fn note_a_pin_win_chord(block: &'static ViewerFacts, chord: u8) {
    if let Some(count) = PIN_WIN_CHORDS.in_block(block).get(chord as usize) {
        count.fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// Drain the serving block's `PIN_KEY_PRESSES` (swap each counter to 0) into one command index per
/// press, ascending command index (`PIN_KEY_COMMANDS` order; inter-command arrival order is lost).
pub(crate) fn take_pin_key_presses() -> Vec<u8> {
    PIN_KEY_PRESSES
        .iter()
        .enumerate()
        .flat_map(|(command, count)| {
            std::iter::repeat_n(command as u8, count.swap(0, Ordering::AcqRel) as usize)
        })
        .collect()
}

/// Increment `block`'s `PIN_KEY_PRESSES[command]` and wake that viewer loop (`wake_the_viewer_of`);
/// out-of-range `command` is ignored.
///
/// CONTRACT: runs on the `WH_KEYBOARD_LL` callback thread — one `fetch_add`, no lock/allocation/wait;
/// per-command counters keep multiplicity but not inter-command order. `block` must be the pin block
/// from `the_pin_of_the_window` for the caret's window (`src/shell/key_input.rs`), because the key
/// was swallowed for that window only.
pub(crate) fn note_a_pin_key_command(block: &'static ViewerFacts, command: u8) {
    if let Some(count) = PIN_KEY_PRESSES.in_block(block).get(command as usize) {
        count.fetch_add(1, Ordering::AcqRel);
        wake_the_viewer_of(block);
    }
}

/// Test-only: count of pin-key commands the keyboard hook counted on this thread
/// (`src/shell/key_input.rs::key_hook_proc`).
///
/// WHY: tells the two key roads apart — a key counted here never became a `WM_KEYDOWN` message, while
/// one answered by the pin's own window never passes here (see `src/shell/key_input.rs::pin_owns_caret`).
/// Test-only `static` rather than a `SeamFacts` field so the shared section layout has no test-only slot.
#[cfg(test)]
pub(crate) static PIN_KEY_COUNTED: AtomicU64 = AtomicU64::new(0);

/// Test-only read of `PIN_KEY_COUNTED` (`Relaxed`).
#[cfg(test)]
pub(crate) fn pin_key_counted() -> u64 {
    PIN_KEY_COUNTED.load(Ordering::Relaxed)
}

/// Per-block: whether the playlist band's search field holds the pin caret, published each tick by
/// `src/ui/preview_window/event_loop.rs` (`publish_playlist_search_up`, from
/// `src/ui/preview_window/pin_playlist.rs::search_has_focus`).
///
/// WHY atomic: read in `WH_KEYBOARD_LL` (`the_playlist_search_is_up`), which may not take the playlist
/// lock (`THE_PLAYLIST`). GOTCHA: while true (like `PIN_FIND_BAR_UP`),
/// `src/shell/key_input.rs::the_pin_answers_key` passes every key on so `TranslateMessage` can make
/// the field's `WM_CHAR`.
pub(crate) static PIN_PLAYLIST_SEARCH_UP: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_playlist_search_up);

/// Acquire load of `PIN_PLAYLIST_SEARCH_UP.in_block(block)`; called by `src/shell/key_input.rs` for
/// the caret block.
pub(crate) fn the_playlist_search_is_up(block: &'static ViewerFacts) -> bool {
    PIN_PLAYLIST_SEARCH_UP
        .in_block(block)
        .load(Ordering::Acquire)
}

/// Store the serving block's `PIN_PLAYLIST_SEARCH_UP` (Release); called each tick from
/// `src/ui/preview_window/event_loop.rs` as `pinned() && pin_playlist::search_has_focus()`.
pub(crate) fn publish_playlist_search_up(focused: bool) {
    PIN_PLAYLIST_SEARCH_UP.store(focused, Ordering::Release);
}

/// Per-block: whether a find bar is open over the standing pin's page, published each tick by
/// `publish_find_bar_up` from `src/ui/preview_window/text_find.rs::is_open`.
///
/// WHY atomic: read in `WH_KEYBOARD_LL` (`the_find_bar_is_up`), while `is_open()` takes the
/// `CURRENT_MEDIA` lock. GOTCHA: true makes `src/shell/key_input.rs::the_pin_answers_key` pass every
/// key on (same as `PIN_PLAYLIST_SEARCH_UP`) so a swallowed key cannot suppress the field's `WM_CHAR`.
pub(crate) static PIN_FIND_BAR_UP: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_find_bar_up);

/// Publish the serving block's `PIN_FIND_BAR_UP` (Release); called each tick from
/// `src/ui/preview_window/event_loop.rs` as `pinned() && text_find::is_open()`.
///
/// GOTCHA: a swallowed key never becomes a character — `TranslateMessage` runs after every low-level
/// hook returns, so `WM_CHAR` exists only for a key-down the hook passed on. Hence a find bar reads
/// keys from its window procedure (`src/ui/preview_window/text_find.rs::key_edit_with`), not from
/// the hook's command counters.
pub(crate) fn publish_find_bar_up(open: bool) {
    PIN_FIND_BAR_UP.store(open, Ordering::Release);
}

/// Per-block packed bitfield (`image`=1, `video`=2, `engine`=4, `custom`=8, `custom_active`=16,
/// `custom_settling`=32): which of this app's surfaces the pointer is on, published each tick.
///
/// CONTRACT: written by `publish_preview_cursor_hover`; decoded by `cursor_preview_hover` into
/// `PreviewCursorHover`. `custom_active`/`custom_settling` are not in `any()` and do not feed
/// `PREVIEW_UNDER_POINTER` (`publish_current_preview_hover` passes `preview_hover.any()`).
/// WHY published: the hook cannot find these surfaces itself — the preview/pin layered window, the
/// player window, the engine window and a spawned custom program's window belong to the viewer/custom
/// process; `WindowFromPoint` in the tray would name handles it cannot interpret, and the hook asks
/// what is shown rather than what the desktop holds.
/// GOTCHA: up to one tick stale; the hand that just put a surface under the pointer is not also
/// turning the wheel. Same publish-don't-ask road as `PIN_KEYS_OWNER`.
static PREVIEW_HOVER: Fact<AtomicU32> = Fact::of(|facts| &facts.preview_hover);

/// Decode `PREVIEW_HOVER` (Acquire) into `PreviewCursorHover` (`image`/`video`/`engine`/`custom`
/// plus `custom_active`/`custom_settling`).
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

/// Pack `PreviewCursorHover` into the serving block's `PREVIEW_HOVER` (Release); caller is
/// `src/ui/preview_window/event_loop.rs::publish_current_preview_hover`.
pub(crate) fn publish_preview_cursor_hover(hover: PreviewCursorHover) {
    let published = u32::from(hover.image)
        | (u32::from(hover.video) << 1)
        | (u32::from(hover.engine) << 2)
        | (u32::from(hover.custom) << 3)
        | (u32::from(hover.custom_active) << 4)
        | (u32::from(hover.custom_settling) << 5);

    PREVIEW_HOVER.store(published, Ordering::Release);
}

/// Per-block screen box of the preview surface on screen (`PublishedRegion`, signed `i16` edges;
/// `None` when nothing is up). Published each tick by `src/ui/preview_window/event_loop.rs` from
/// `src/ui/preview_window/requests.rs::preview_screen_rect`: `webview_preview::screen_rect()` when an
/// engine document is shown, else the pin/preview/player window rect.
pub(crate) static PREVIEW_SCREEN_RECT: PublishedRegion =
    PublishedRegion::of(|facts| &facts.preview_rect);

/// The serving block's `PREVIEW_SCREEN_RECT`, or `None` when no preview surface is up.
///
/// CONTRACT: for an engine-drawn document this is the engine window's box (`webview_preview::screen_rect`),
/// because a page that runs is held through the rectangle the engine put its window in and the hook
/// cannot ask the engine itself (see `src/ui/preview_window/pointer.rs::preview_pointer_hold`).
pub(crate) fn preview_screen_rect() -> Option<(i32, i32, i32, i32)> {
    PREVIEW_SCREEN_RECT.get()
}

/// Per-block: whether the engine is drawing an HTML page that runs (script executes), as opposed
/// to a static SVG/font specimen.
///
/// CONTRACT: set each tick by `src/ui/preview_window/event_loop.rs` as
/// `webview_preview::showing_path().is_some_and(|path| html_is_engine_drawn(&path))`
/// (`src/ui/preview_window/engine_render.rs::html_is_engine_drawn`); read by `the_engine_page_runs`,
/// `src/shell/explorer_hook/main_loop.rs` (drag arming) and
/// `src/ui/preview_window/pointer.rs::preview_pointer_hold`.
/// WHY published: both inputs (the engine's shown path and the `render_html` switch) live in the
/// viewer process. A running page is held through its own rectangle; an untouchable document is
/// dismissed by the pointer like a picture.
pub(crate) static ENGINE_PAGE_RUNS: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_page_runs);

/// Per-block: whether a drag that began on the engine-drawn page is still down.
///
/// CONTRACT: written by the Explorer hook each tick via
/// `src/ui/preview_window/pointer.rs::note_engine_page_drag` (`src/shell/explorer_hook/main_loop.rs`):
/// armed on a press inside `preview_screen_rect()` while `the_engine_page_runs()`; cleared on a tick
/// with no mouse button down (the only reading that says the drag ended). Read by
/// `src/ui/preview_window/pointer.rs::preview_pointer_hold`; also cleared by `clear_pointer_hold`
/// when the preview comes down.
/// WHY the hook keeps it: a drag cannot be read off where the pointer is now — the page is under the
/// hand only where the drag began; later motion is orbiting/panning.
pub(crate) static ENGINE_PAGE_DRAG: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_page_drag);

/// Acquire load of the serving block's `ENGINE_PAGE_RUNS`; a detached window publishes in its own
/// block, so its page does not drive the hook's press/hold rule.
pub(crate) fn the_engine_page_runs() -> bool {
    ENGINE_PAGE_RUNS.load(Ordering::Acquire)
}

/// Per-block HWND of the engine's document window while one exists, else `0`; written by
/// `src/engines/webview_preview/host.rs` when the window is created/destroyed (`Host` create/close/drop).
///
/// CONTRACT: raw HWND value (not a verdict), Release store where the handle changes, Acquire load on
/// ask (`webview_preview::showing_hwnd` in `src/engines/webview_preview/api.rs`). The tray's key hook
/// compares it with `GetForegroundWindow`/`IsChild` in
/// `src/shell/explorer_hook/window_state.rs::engine_owns_the_keyboard` and judges presses with
/// `window_state::is_our_own_window`.
/// WHY it crosses: the window belongs to the viewer/browser process, so a copy kept beside the engine
/// would read `0` in the tray. No staleness is needed: the writer is the one place the handle changes.
pub(crate) static ENGINE_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.engine_hwnd);

/// Per-block: whether the webview engine is showing any document; published by
/// `src/engines/webview_preview/api.rs` wherever its shown state moves (`SHOWING` alias).
///
/// CONTRACT: read by the Explorer hook's stalled-preview sweep
/// (`src/shell/explorer_hook/probe_trace.rs::end_engines_of_a_stalled_preview` via
/// `webview_preview::is_showing`) and `src/app/updates.rs::the_app_is_idle_with` (silent install).
/// WHY a bool: a browser drawing a document is the preview itself while up, not an engine being kept;
/// callers ask only whether a page is on screen, so no path buffer/torn read crosses the seam.
pub(crate) static ENGINE_SHOWING: Fact<AtomicBool> = Fact::of(|facts| &facts.engine_showing);

/// Per-block: whether a text preview in full mode is on screen (`media.text_state.is_some()`), which
/// lets the pointer rest on it to select/copy and scroll.
///
/// CONTRACT: written by `src/ui/preview_window/pointer.rs::publish_pointer_hold` (cleared by
/// `src/ui/preview_window/pointer.rs::clear_pointer_hold`); read by
/// `src/ui/preview_window/pointer.rs::preview_pointer_hold`, `src/ui/preview_window/text_caret.rs`,
/// `src/ui/preview_window/window_proc.rs`, `src/ui/preview_window/pin_menu.rs`, and
/// `src/ui/preview_window/pointer.rs::publish_text_wheel_boxes` (`TEXT_SIZE_REGION` needs it and `pinned`).
/// GOTCHA: the hold regions are the two boxes below (`HOLD_REGION_JOURNEY`/`HOLD_REGION_PREVIEW`),
/// published by the preview side because the measured window is not the hook's; a pointer the hook
/// dismissed is taken down by `hide_preview` (`src/ui/preview_window/requests.rs`) before the next tick.
pub(crate) static TEXT_PREVIEW_HOLDING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.text_preview_holding);

/// Per-block: whether the preview on screen is the loading spinner (`MediaType::Loading`) of a
/// preview not yet ready.
///
/// CONTRACT: written by `src/ui/preview_window/pointer.rs::publish_pointer_hold` (cleared by
/// `src/ui/preview_window/pointer.rs::clear_pointer_hold`). Holds the pointer through the target item
/// box (`POINTER_ITEM_BOX`) rather than a box of its own: the spinner sits at the hand and follows it,
/// so its own box would be one the pointer could never leave
/// (`src/ui/preview_window/pointer.rs::preview_pointer_hold`).
pub(crate) static WAITING_PREVIEW_HOLDING: Fact<AtomicBool> =
    Fact::of(|facts| &facts.waiting_preview_holding);

/// Per-block pointer-hold boxes (`PublishedRegion` packed atomic word): `HOLD_REGION_JOURNEY` is the
/// journey from the point a hover was opened from to the preview; `HOLD_REGION_PREVIEW` is the
/// preview itself.
///
/// CONTRACT: published by `src/ui/preview_window/pointer.rs::HoldRegions::publish` in order (extra
/// slots withdrawn): a text preview publishes `[journey, preview]`; a pinned window publishes its
/// single box into `HOLD_REGION_JOURNEY` with `HOLD_REGION_PREVIEW` empty.
/// WHY two packed words, not a list: the reader is the Explorer hook tick and the writer is the viewer
/// process — a `Vec` would be a length/heap the other process does not share; each box fits one
/// 64-bit word (`left | top << 16 | right << 32 | bottom << 48`, signed `i16` edges), so a torn box
/// cannot be read. Readers: `src/ui/preview_window/pointer.rs::HoldRegions::holds`,
/// `src/app/updates.rs::the_app_is_idle_with`.
pub(crate) static HOLD_REGION_JOURNEY: PublishedRegion =
    PublishedRegion::of(|facts| &facts.hold_region_journey);
pub(crate) static HOLD_REGION_PREVIEW: PublishedRegion =
    PublishedRegion::of(|facts| &facts.hold_region_preview);

/// Per-block box (packed `PublishedRegion` word) the view drew the item under the pointer in: written
/// with every look (`src/shell/explorer_hook/shell_views.rs` ->
/// `src/ui/preview_window/pointer.rs::publish_pointer_item_box`) and cleared on the preview side when
/// a keyboard preview starts or the window is hidden (`src/ui/preview_window/requests.rs` ->
/// `src/ui/preview_window/pointer.rs::clear_pointer_item_box`).
///
/// CONTRACT: both sides read it — holds a reveal to the item a hover was resolved from
/// (`src/ui/preview_window/pointer.rs::pointer_item_holds`), detects a pointer that crossed to
/// another row (`src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item`), and
/// anchors the spinner's pointer hold. One atomic word, not a locked `Option`: hook callbacks take no
/// lock, and a torn read would name a box no item is drawn in.
pub(crate) static POINTER_ITEM_BOX: PublishedRegion =
    PublishedRegion::of(|facts| &facts.pointer_item_box);

/// Per-block left-button state (`PIN_MEDIA_LEFT_DOWN`) and monotonic press count
/// (`PIN_MEDIA_LEFT_PRESSES`), published by the one reader of the buttons
/// (`src/shell/explorer_hook/input.rs::pinned_mouse_buttons` ->
/// `src/ui/preview_window/pin_drag.rs::publish_pin_media_press`).
///
/// WHY: `GetAsyncKeyState`'s press bit (bit 0) is consumed by the first reader on any thread; the
/// preview side must not re-read it. The count is a counter, not a bit, because the preview thread
/// polls slower than the hook writes — a re-set bit reads as no press at all
/// (`src/ui/preview_window/pin_drag.rs::left_button_down`,
/// `src/ui/preview_window/pin_drag.rs::pin_media_press_count`).
pub(crate) static PIN_MEDIA_LEFT_DOWN: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_media_left_down);
pub(crate) static PIN_MEDIA_LEFT_PRESSES: Fact<AtomicU64> =
    Fact::of(|facts| &facts.pin_media_left_presses);

/// Publish the standing pin's own button boxes (`[Option<ScreenRegion>; PIN_BUTTONS]`, screen
/// coordinates, each packed into the serving block's `pin_buttons` cells by `pack_a_box`).
///
/// CONTRACT: called each tick by `src/ui/preview_window.rs::publish_pin_button_boxes`; cleared with
/// `[None; PIN_BUTTONS]` by `src/ui/preview_window/pin_window.rs::end_pin`.
/// WHY boxes rather than a button mask or chrome verdict: the hook asks about a point; the alternative
/// (publish the pin's whole chrome geometry — content box, band rows, display scale/options — and
/// re-lay out buttons in the tray) crosses more facts and can disagree with the window procedure's
/// own hit test. Boxes let the hook intersect inside its callback (`pin_button_covers`).
pub(crate) fn publish_pin_buttons(boxes: [Option<(i32, i32, i32, i32)>; PIN_BUTTONS]) {
    let published = the_serving_facts().pin_buttons.as_slice();
    for (cell, region) in published.iter().zip(boxes) {
        cell.store(pack_a_box(region), Ordering::Release);
    }
}

/// Whether a screen point is inside one of the standing pin's published button boxes.
///
/// CONTRACT: boxes are half-open (`x >= left && x < right && y >= top && y < bottom`), matching the
/// window hit test and the button's own press.
/// INVARIANT: only the block returned by `the_pin_block()` (`PIN_UP` set) is consulted, so stale
/// `pin_buttons` in a block with no pin up are ignored; a detached window has no pin block and its
/// press is read from `preview_window_rect` instead.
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

/// Per-block `GetTickCount64` value (ms since machine start) of the preview loop's last tick; `0` =
/// never ticked. Read by `preview_stall_ms`; monotonic and readable from every process.
static PREVIEW_ALIVE_TICK_MS: Fact<AtomicU64> = Fact::of(|facts| &facts.preview_alive_tick_ms);

/// Age in milliseconds of the serving block's last preview-loop tick; `0` when
/// `PREVIEW_ALIVE_TICK_MS` is `0` (never ticked) or the clock has not advanced past it.
///
/// UNIT: milliseconds, `tick_millis()` minus the stored tick (`saturating_sub`).
/// CONTRACT: reads the serving viewer block's `PREVIEW_ALIVE_TICK_MS` (Relaxed) and this process's
/// `tick_millis()`; grows while the loop is stuck in work that has not returned. Never waits on or
/// probes the loop — one number read. Caller: `src/shell/explorer_hook/main_loop.rs` stall sweep
/// (`src/shell/explorer_hook/view_sort.rs::PREVIEW_STALL_MS`).
/// WHY monotonic ms, not `Instant`: the two ends are different processes and wall clock can step. A
/// detached window publishes in its own block, so its stall is not the serving viewer's.
pub(crate) fn preview_stall_ms() -> u64 {
    let alive = PREVIEW_ALIVE_TICK_MS.load(Ordering::Relaxed);
    if alive == 0 {
        return 0;
    }

    let now = tick_millis();
    now.saturating_sub(alive)
}

/// Store `tick_millis()` into the serving block's `PREVIEW_ALIVE_TICK_MS` (Relaxed); called every
/// tick by `src/ui/preview_window/tick.rs::note_preview_alive`, whether the tick did work or not.
pub(crate) fn note_the_preview_ticked() {
    PREVIEW_ALIVE_TICK_MS.store(tick_millis(), Ordering::Relaxed);
}

/// Milliseconds since machine start (`GetTickCount64`), monotonic and readable from every process.
///
/// Callers: `note_the_preview_ticked`/`preview_stall_ms`, `src/app/afk.rs` (`LAST_ACTIVITY_TICK_MS`),
/// `src/app/away_flush.rs`, office/libreoffice TTL tests.
pub(crate) fn tick_millis() -> u64 {
    // Safety: asks the kernel for a counter; nothing is dereferenced.
    unsafe { GetTickCount64() }
}

/// Milliseconds since Unix epoch (`SystemTime`), `0` if the clock is before the epoch; currently
/// unused (`#[allow(dead_code)]`).
///
/// GOTCHA: wall clock can step — do not use for durations, ordering or cross-process clocks;
/// `tick_millis()` is the monotonic clock.
#[allow(dead_code)]
pub(crate) fn unix_millis() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|age| age.as_millis() as u64)
        .unwrap_or_default()
}

/// Notices from the preview side to the tray side: over the shared `tray_ring` in two-process mode, or
/// the process-local `TRAY_CHANNEL` in a single-process run.
///
/// CONTRACT: one-way, never answered, one variant per thing the tray alone owns (the config file
/// behind a setting, the tray's toggle switch, the hook trace file, the viewer-spawn record). The
/// sender never blocks (`send_tray`): a preview thread blocked on the tray would be a picture frozen
/// while a menu is open. Receiver:
/// `src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`.
pub(crate) enum TrayMessage {
    /// The pin's `Always on Top` was toggled from the pin itself (caption button or bound command).
    ///
    /// CONTRACT: tray receiver calls `src/shell/tray/commands/toggles.rs::toggle_pin_always_on_top`,
    /// which flips config and sends `PreviewMessage::PinChanged` back, so the pin updates only after
    /// the file is written. Sender:
    /// `src/ui/preview_window/pin_lifecycle.rs::toggle_pin_always_on_top_from_the_pin`.
    /// GOTCHA: a detached window with `Shared Across Windows` off flips its own local value and sends
    /// no message.
    TogglePinAlwaysOnTop,
    /// The preview shortcut (`toggle_key`) was pressed: switch previews off/on.
    ///
    /// CONTRACT: presses are counted globally by the keyboard/mouse hooks
    /// (`src/shell/key_input.rs::note_toggle_edge` -> `TOGGLE_PRESSES`), claimed one at a time and
    /// sent by `src/ui/preview_window/event_loop.rs` (re-queued when `send_tray` returns false); tray
    /// receiver calls `src/shell/tray/commands/toggles.rs::toggle_by_the_toggle_key`. The loop drains
    /// it only because the tray owns the switch.
    TogglePreviewEnabled,
    /// One already-formatted line for the hook's click trace (`seam::note_a_pin_click`).
    ///
    /// CONTRACT: tray receiver `src/shell/explorer_hook/probe_trace.rs::note_a_pin_click_line` writes
    /// it only when `RHP_PIN_TRACE` is set; the sender gates on `RHP_HOOK_TRACE || RHP_PIN_TRACE`.
    /// It is a `String` because formatting happens in the viewer (the `format!` runs before the gate)
    /// and the receiving process owns the trace file.
    PinClick(String),
    /// A viewer's pin detached into a window of its own; carries the detached process's pid.
    ///
    /// CONTRACT: sent first by `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window` before
    /// the flip; tray receiver `src/app/viewer.rs::another_viewer_is_owed(pid)` records the pid as a
    /// detached viewer window (`note_a_detached_viewer`) and spawns a replacement serving viewer. That
    /// process stays on screen drawing its own window, no longer a tray pin and no longer reading the
    /// preview ring.
    ViewerDetached(u32),
}

/// One message encoded as the fixed-size bytes a seam ring slot carries: tag, text buffer, numbers.
///
/// CONTRACT: `#[repr(C)]`, `Copy`, no pointers and no heap, so it reads identically across processes
/// and can be written from a hook thread without a lock. A variant whose payload is not a fixed number
/// of bytes is not carried at all (`of_preview` returns `None`, e.g. `PreviewMessage::PinAnswered`).
/// UNIT: `text` is `[u16; SEAM_TEXT_UNITS]` (512 UTF-16 units) with `text_len` valid units; `numbers`
/// is `[i64; SEAM_NUMBERS]` (10), variant-defined order. Text holds either a path or a click-trace
/// line (short); one shared buffer avoids a second length to keep in sync.
#[repr(C)]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct SeamMessage {
    /// Variant tag: one of the `SeamMessage::SHOW`..`CONFIG_CHANGED` associated constants (`0` = empty).
    tag: u8,
    /// UTF-16 buffer: the path a variant names or the line a notice carries; first `text_len` units valid.
    text: [u16; SEAM_TEXT_UNITS],
    text_len: u32,
    /// Variant payload numbers in the order `of_preview`/`of_tray` wrote them; `SEAM_NUMBERS` (10) slots.
    numbers: [i64; SEAM_NUMBERS],
}

impl SeamMessage {
    /// Empty slot: tag 0, zeroed text and numbers; initial value of `SeamRing` slots and `of`'s base.
    const EMPTY: Self = Self {
        tag: 0,
        text: [0; SEAM_TEXT_UNITS],
        text_len: 0,
        numbers: [0; SEAM_NUMBERS],
    };

    // Wire tags. Plain u8 constants, not a repr enum: a tag read from a shared section may be a value
    // this build does not know, and unknown tags must decode to None (as_preview/as_tray), not be UB.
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

    /// Build a slot with `tag` and up to `SEAM_NUMBERS` numbers in order, no text; numbers beyond
    /// `SEAM_NUMBERS` are silently dropped (`every_carried_preview_message_survives_a_slot` guards
    /// the bound).
    fn of(tag: u8, numbers: &[i64]) -> Self {
        let mut carried = [0; SEAM_NUMBERS];
        // GOTCHA: zip truncates to SEAM_NUMBERS; round-trip tests fail if any variant outgrows the slot.
        for (into, from) in carried.iter_mut().zip(numbers) {
            *into = *from;
        }

        Self {
            tag,
            numbers: carried,
            ..Self::EMPTY
        }
    }

    /// Append UTF-16 `text` units to the slot; `None` if it would exceed `SEAM_TEXT_UNITS`.
    ///
    /// WHY drop rather than truncate: a truncated path would name another file. Bound is 512 UTF-16
    /// units; a longer path is a lost message (traced by `note_a_name_a_slot_could_not_carry` in a
    /// process with no local preview channel).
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

    /// Decode `text[..text_len]` as UTF-16 to a `PathBuf`; `None` when `text_len == 0`.
    fn path(&self) -> Option<PathBuf> {
        if self.text_len == 0 {
            return None;
        }

        Some(PathBuf::from(OsString::from_wide(
            &self.text[..self.text_len as usize],
        )))
    }

    /// Decode `text[..text_len]` as lossy UTF-16 to a click-trace line.
    fn line(&self) -> String {
        String::from_utf16_lossy(&self.text[..self.text_len as usize])
    }

    /// Encode a `PreviewMessage` into a slot, or `None` when it cannot cross a ring slot.
    ///
    /// CONTRACT: one arm per ring-carried variant; `PreviewMessage::PinAnswered` is the only `None`.
    /// WHY it is not carried: `PinPlanned` (`src/ui/preview_window/pin_walk.rs`) holds a whole walk
    /// (`PinStep`, `Vec<PathBuf>`) or an `OpenWith` name — not a fixed number of bytes. It never needs
    /// to cross: the planner runs in the process that asked and answers on its own channel
    /// (`send_preview_here`).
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

    /// Encode a `TrayMessage` into a slot; `Some` for every current variant.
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

    /// Decode this slot as a `PreviewMessage`, or `None` for a tray tag or an unknown tag.
    ///
    /// GOTCHA: an unknown or wrong-direction tag returns `None` and the message is dropped — never
    /// interpret the payload of a slot whose tag this build does not know. `self.path()?` also makes a
    /// text-bearing tag with `text_len == 0` return `None`.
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

    /// Decode this slot as a `TrayMessage`; `None` for a preview tag or unknown tag (see `as_preview`).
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

/// Encode a slot flag: `1` for true, `0` for false (decoded with `!= 0`).
const fn a_flag(flag: bool) -> i64 {
    if flag {
        1
    } else {
        0
    }
}

/// Encode a box as `(left, top, right, bottom)` `i64`s, or four zeros for `None`.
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

/// Decode `(left, top, right, bottom)` from `numbers[at..at + 4]` as `i32` (caller checks the flag).
fn box_of(numbers: &[i64], at: usize) -> ScreenRegion {
    let edge = |at: usize| numbers[at] as i32;
    (edge(at), edge(at + 1), edge(at + 2), edge(at + 3))
}

/// Trace that a ring message was dropped because its ring was full; prints to stderr only when
/// `RHP_SEAM_TRACE` is set.
///
/// Called from `SeamRing::push` on the sender's thread (`direction` = `"preview"`/`"tray"`). WHY no
/// wait: a full ring drops rather than blocks a low-level hook callback; the trace exists to diagnose
/// undersized rings (`SEAM_RING_SLOTS`).
fn note_a_lost_message(direction: &str) {
    if std::env::var_os("RHP_SEAM_TRACE").is_none() {
        return;
    }

    eprintln!("seam: the {direction} ring is full, message dropped");
}

/// Trace that a `PreviewMessage` had no slot (`of_preview` -> `None`: a name over `SEAM_TEXT_UNITS` or
/// `PinAnswered`) and `send_preview_here` had no local channel; stderr only under `RHP_SEAM_TRACE`.
///
/// Called from the `send_preview` fall-through. In practice only the tray hits it: a path longer than
/// `SEAM_TEXT_UNITS` (512 UTF-16 units) is a hover the viewer never hears; a viewer has its own
/// channel for planner answers (`send_preview_here`).
fn note_a_name_a_slot_could_not_carry() {
    if std::env::var_os("RHP_SEAM_TRACE").is_none() {
        return;
    }

    eprintln!("seam: a name longer than a slot carries, and this process reads no channel: message dropped");
}

/// Process-local fallback channel for `TrayMessage`s, used only while `the_rings_carry_messages()` is
/// false (single-process run / no viewer): `send_tray` sends, `take_tray_messages` receives.
///
/// WHY lazy and self-contained: the preview thread (writer) and the hook loop (reader) start in either
/// order and neither is told about the other's start-up. Queue rather than atomic: a click-trace line
/// is a `String` and asks must be answered in send order. Locks are safe here — not called from a
/// low-level hook callback.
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

/// Named manual-reset event (`<run-name>-tray`) that `send_tray` and `wake_tray` signal and
/// `wait_for_the_tray` waits on then resets.
///
/// WHY its own event, not `preview_channel_event`: the preview loop waits on the preview event for
/// hovers and the hook loop waits here for tray messages/presses; a shared manual-reset event reset
/// by one waiter would wake the other with nothing to read.
/// GOTCHA: created once via `Lazy`; a `CreateEventW` failure yields handle `0` (waits time out, signals
/// fail harmlessly).
pub(crate) fn tray_channel_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-tray");
        // Safety: `name` is a live NUL-terminated UTF-16 buffer (`the_seam_name` appends 0); no
        // security descriptor (`None`); manual-reset (`true`) so every waiter wakes.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Signal `tray_channel_event()` to wake the Explorer hook loop (`wait_for_the_tray`) without a tray
/// message.
///
/// CONTRACT: callers are edges the hook loop must see at once rather than after its held-back sleep
/// (up to ~1 s): pin-key press (`note_a_pin_press_at`), config commit (`src/config/mod.rs::commit_config`),
/// trigger edge (`src/shell/key_input.rs::note_trigger_edge`), listing selection event
/// (`src/shell/explorer_hook/selection_events.rs`), pin-up transition
/// (`src/ui/preview_window/pin_window.rs::publish_pin_up`), shutdown.
pub(crate) fn wake_tray() {
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(tray_channel_event());
    }
}

/// Named run-wide manual-reset event (`<run-name>-config`) every `watch_the_configuration` thread
/// waits on (`src/main.rs`); signalled on config publish/commit and on shutdown (`wake_config_watcher`).
///
/// WHY manual-reset: one `SetEvent` releases all waiting watchers (tray and every viewer process).
/// GOTCHA: each waiter resets after its wait, so a watcher not yet waiting can miss a signal —
/// `wake_config_watcher` also wakes every viewer loop to reload. Handle `0` if creation failed.
pub(crate) fn config_changed_event() -> HANDLE {
    static EVENT: Lazy<isize> = Lazy::new(|| {
        let name = the_seam_name("-config");
        // Safety: `name` is a live NUL-terminated UTF-16 buffer (`the_seam_name` appends 0); no
        // security descriptor (`None`); manual-reset (`true`) so every waiting process wakes.
        unsafe { CreateEventW(None, true, false, PCWSTR(name.as_ptr())) }
            .map(|handle| handle.0 as isize)
            .unwrap_or_default()
    });

    HANDLE(*EVENT as *mut core::ffi::c_void)
}

/// Wake every configuration watcher: signal `config_changed_event()`, then wake each asked block's
/// viewer loop (`wake_the_viewer_of`) so detached windows reload without waiting out their idle wait.
pub(crate) fn wake_config_watcher() {
    // Safety: an event created once for the process, signalled: nothing here is dereferenced.
    unsafe {
        let _ = SetEvent(config_changed_event());
    }
    // GOTCHA: the config event is one manual-reset event for the whole run and each watcher resets it
    // after its wait, so a watcher not yet waiting can miss it. Waking every viewer loop too lets a
    // detached window notice the generation bump on its next tick instead of after its idle wait.
    for block in asked_blocks().iter().flatten() {
        wake_the_viewer_of(block);
    }
}

/// Send a `TrayMessage` to the tray side (seam `tray_ring` when `the_rings_carry_messages()`, else
/// process-local `TRAY_CHANNEL`), signal `tray_channel_event()`, and return whether it was carried.
///
/// ORDER: the message is pushed/sent before the event is signalled, so an armed wait can only be woken
/// by something readable. GOTCHA: on the ring path a full ring still signals (a woken reader drains and
/// frees slots) but returns `false`; on the fallback path a failed send returns `false` and does not
/// signal. Callers holding state behind the message (e.g. the toggle drain's
/// `requeue_one_preview_toggle_press`) keep it until a send returns `true`.
pub(crate) fn send_tray(message: TrayMessage) -> bool {
    if the_rings_carry_messages() {
        // GOTCHA: a full tray ring drops the notice rather than blocking — a preview thread waiting on
        // the tray would freeze the picture while a menu is open.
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

/// Drain all tray messages received since the last call, in FIFO order.
///
/// CONTRACT: pops the run's `tray_ring` when `the_rings_carry_messages()` (slots whose tag is not a
/// tray tag are skipped), else drains process-local `TRAY_CHANNEL` via `try_recv`.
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

/// Wait for a tray message or `wait_ms` to pass, whichever comes first.
///
/// CONTRACT: the Explorer hook loop's sleep; waits on the manual-reset `tray_channel_event()`
/// (signalled by `send_tray` and `wake_tray`), then resets it, so a message is answered when it
/// lands and an idle wait is still exactly `wait_ms`.
/// UNIT: `wait_ms` milliseconds, truncated to `u32` for `WaitForSingleObject`.
/// GOTCHA: the hook loop thread pumps no window messages — its low-level hook callbacks arrive on
/// the `src/shell/hook_thread.rs` threads (`src/shell/key_input.rs`, `src/shell/wheel_input.rs`) —
/// so this is one kernel wait with no message queue to serve.
pub(crate) fn wait_for_the_tray(wait_ms: u64) {
    let event = tray_channel_event();
    unsafe {
        let _ = WaitForSingleObject(event, wait_ms as u32);
        let _ = ResetEvent(event);
    }
}

/// Send one pin-trace line from the preview side to the Explorer hook's trace file
/// (`TrayMessage::PinClick`; consumed by `src/shell/explorer_hook/main_loop.rs` ->
/// `src/shell/explorer_hook/probe_trace.rs::note_a_pin_click_line`).
///
/// WHY the gate is read here: this side pays for formatting the line, so a run with neither
/// `RHP_HOOK_TRACE` nor `RHP_PIN_TRACE` sends nothing. GOTCHA: the receiver writes only under
/// `RHP_PIN_TRACE` (`probe_trace::pin_trace_asked`), and env vars are per process.
pub(crate) fn note_a_pin_click(line: String) {
    if std::env::var_os("RHP_HOOK_TRACE").is_some() || std::env::var_os("RHP_PIN_TRACE").is_some() {
        send_tray(TrayMessage::PinClick(line));
    }
}

/// Per-block flag: a standing pin was asked to come down; consumed on read by the preview loop.
///
/// CONTRACT: written `true` into every asked block by `ask_the_pin_to_come_down`
/// (`src/ui/preview_window/requests.rs::request_pin_end` from the Explorer hook when
/// `!pin_may_stand`, the pin's own hand-over/OpenWith roads, and Shell close/`WM_POWERBROADCAST`
/// resume via `src/ui/preview_window/window_proc.rs::close_asked_of_the_window`). The preview loop
/// swaps it to `false` and ends the pin with `end_pin_state(Reason::Asked)`
/// (`src/ui/preview_window/event_loop.rs`, `src/ui/preview_window/pin_lifecycle.rs`); the caption
/// cross is separate (`PinCommand::Close` -> `Reason::Closed`).
/// GOTCHA: a detached window consumes the flag and ignores it; its own close arrives as
/// `ask_pin(PinCommand::Close)` (`src/ui/preview_window/window_proc.rs::close_asked_of_the_window`).
pub(crate) static PIN_END_REQUESTED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_end_requested);

/// Per-block flag: put the pin's menu (card menu or bubble menu) away without ending the pin.
///
/// CONTRACT: written `true` into every asked block by `ask_the_pin_menu_to_come_down`
/// (`src/ui/preview_window/requests.rs::request_pin_menu_dismiss`), raised by the Explorer hook
/// when a press lands outside the pin's own window (`src/shell/explorer_hook/main_loop.rs`);
/// swapped to `false` on the preview loop's tick by `take_pin_menu_dismiss`
/// (`src/ui/preview_window/pin_menu.rs`). Only the menu goes; the pin is left standing.
/// GOTCHA: the pin window is `WS_EX_NOACTIVATE` and holds no capture, so a press on another window
/// never reaches its window procedure — the hook's poll is the only side that sees it.
pub(crate) static PIN_MENU_DISMISS_REQUESTED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.pin_menu_dismiss_requested);

/// Per-block flag: a press landed inside the pin's own menu (card popup/flyout or bubble menu).
///
/// CONTRACT: set by the preview side (`src/ui/preview_window/pin_menu.rs::note_pin_menu_pressed`,
/// also `src/ui/preview_window/pin_bubble.rs`), cleared once on read by the Explorer hook
/// (`src/shell/explorer_hook/pin_watch.rs` via `take_pin_menu_pressed` -> `take_a_pin_flag`), so
/// the press counts as the pin's own (`src/shell/explorer_hook/window_state.rs::press_is_on_the_pins_menu`).
pub(crate) static PIN_MENU_PRESSED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_menu_pressed);

/// Per-block flag: a pin has ended since the last read; cleared on read.
///
/// CONTRACT: set by `src/ui/preview_window/pin_window.rs::end_pin`; taken once by the Explorer hook
/// (`take_a_pin_flag` in `src/shell/explorer_hook/main_loop.rs::run_explorer_hook`) so the file the
/// pin was on is read as a new hover, due at once rather than after the re-hover delay
/// (`reset_for_pin_resume`; read beside `PIN_HANDED_OFF`).
pub(crate) static PIN_RESUMED: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_resumed);

/// Per-block flag: the pin that ended was handed off to another program rather than closed by the
/// user; cleared on read.
///
/// CONTRACT: set by `src/ui/preview_window/pin_window.rs::note_pin_handed_off`, taken once by the
/// Explorer hook beside `PIN_RESUMED` (`src/shell/explorer_hook/main_loop.rs::run_explorer_hook`).
/// Closed = pointer on something new; handed off = the hand left for another program, so the hook
/// suspends previews until the user's next input (`reset_for_pin_resume`).
pub(crate) static PIN_HANDED_OFF: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_handed_off);

/// Per-block flag: a pin is up for the tray's view of the run (a window of its own with a caption,
/// standing or collapsed into its bubble).
///
/// CONTRACT: lock-free copy written by `publish_pin_up` in `src/ui/preview_window/pin_window.rs`
/// beside that module's own `PIN_UP_HERE`. Detach clears this copy so the tray drops the pin and
/// hovers resume (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`). The Explorer
/// hook's tick is arranged around it: hovers stay quiet, the stray-player sweep is held, and the
/// trigger key is muted unless `Affect Pin Mode` asks for it (`src/shell/explorer_hook/main_loop.rs`).
/// WHY published: a hook callback that took the preview thread's lock would stall Explorer behind a
/// preview thread that stopped turning.
pub(crate) static PIN_UP: Fact<AtomicBool> = Fact::of(|facts| &facts.pin_up);

/// Whether any asked block has `PIN_UP` set, without taking a lock (see `the_pin_block`).
///
/// CONTRACT: the tray asks every live block (`asked_blocks`); a viewer asks only its own block.
/// A block whose owner process died is skipped (`SeamFacts::blocks` -> `owner_is_alive`), so a
/// crashed viewer's stale `PIN_UP` cannot hold every preview back for the rest of the run.
/// GOTCHA: a pin detached into a window of its own clears `PIN_UP` (hovers resume); only the
/// detached window's own `PIN_UP_HERE` stays set (`src/ui/preview_window/pin_window.rs`).
pub(crate) fn the_pin_is_up() -> bool {
    the_pin_block().is_some()
}

/// Per-block flag: a cold pin press is owed a promotion through its synthetic hover.
///
/// CONTRACT: published by the preview loop (`src/ui/preview_window/event_loop.rs::note_cold_promote_owed`
/// -> `publish_cold_pin_promotion_owed`) from its `cold_promote_owed`; read by the Explorer hook
/// before its held-back one-shot hide (`src/shell/explorer_hook/main_loop.rs::a_hold_back_hide_is_taken`)
/// so the hide cannot take the hover down — and bump `HIDDEN_EPOCH` in
/// `src/ui/preview_window/requests.rs::hide_preview` — before the press settles into the pin it is owed.
pub(crate) static COLD_PIN_PROMOTION_OWED: Fact<AtomicBool> =
    Fact::of(|facts| &facts.cold_pin_promotion_owed);

/// Publish whether a cold pin press is owed a promotion (see `COLD_PIN_PROMOTION_OWED`).
pub(crate) fn publish_cold_pin_promotion_owed(owed: bool) {
    COLD_PIN_PROMOTION_OWED.store(owed, Ordering::Release);
}

/// Whether a cold pin press is owed a promotion (see `COLD_PIN_PROMOTION_OWED`).
pub(crate) fn a_cold_pin_promotion_is_owed() -> bool {
    COLD_PIN_PROMOTION_OWED.load(Ordering::Acquire)
}

/// The asked block whose `PIN_UP` is set, or `None` where no pin is up (see `PIN_UP`).
///
/// CONTRACT: `pin_is_on_its_way_to` and `pinned_path` ask this block and no other; `a_window_of_the_pin`
/// and `preview_window_rect` ask it first, so a stale block with no pin up cannot answer for the
/// standing pin's facts. GOTCHA: a detached window of its own has no `PIN_UP` and so no pin block
/// (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`).
fn the_pin_block() -> Option<&'static ViewerFacts> {
    asked_blocks()
        .iter()
        .flatten()
        .copied()
        .find(|block| PIN_UP.in_block(block).load(Ordering::Acquire))
}

/// Take a one-shot pin flag (`PIN_RESUMED`, `PIN_HANDED_OFF`, `PIN_MENU_PRESSED`) from the first
/// asked block that has it set, clearing it (`swap(false)`): a pin is one window of the run's
/// wherever it stands, and a flag is said once.
pub(crate) fn take_a_pin_flag(flag: &Fact<AtomicBool>) -> bool {
    asked_blocks()
        .iter()
        .flatten()
        .any(|block| flag.in_block(block).swap(false, Ordering::AcqRel))
}

/// The non-zero window handle a block published in `window`, or `0` where none did
/// (see `PIN_BUBBLE_HWND`, `PIN_MENU_HWND`).
///
/// ORDER: `the_pin_block()` is asked first, so a stale handle in a block with no pin up cannot
/// stand in for the standing pin's own window. Only where that pin has no such window (`0`, or no
/// `PIN_UP` block at all) are the other asked blocks scanned: a detached window publishes its
/// bubble and menu while no tray `PIN_UP` is up.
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

/// Per-block handle: the round bubble window a collapsed pin leaves on screen (the pin's media
/// thumbnail or kind mark), which also grows to carry the bubble's own menu panel.
///
/// CONTRACT: published by the preview thread (`src/ui/preview_window/pin_bubble.rs`), cleared on
/// pin end (`src/ui/preview_window/pin_window.rs::end_pin`); read through `the_bubble_window()` by
/// the Explorer hook and the tray, lock-free like `PIN_UP`, so a press read on the tick after a
/// menu row was pressed is told from one on the file the panel covered
/// (`src/shell/explorer_hook/window_state.rs::bubble_window_is_at`).
pub(crate) static PIN_BUBBLE_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_bubble_hwnd);

/// Per-block handle: the floating layered window a standing pin's card menu is drawn in
/// (`src/ui/preview_window/pin_menu_window.rs`; read through `the_menu_window()`; see `PIN_BUBBLE_HWND`).
pub(crate) static PIN_MENU_HWND: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_menu_hwnd);

/// The collapsed pin's bubble window of this run, or `0` where none (`PIN_BUBBLE_HWND`;
/// `the_pin_block` first, then the other asked blocks).
pub(crate) fn the_bubble_window() -> isize {
    a_window_of_the_pin(&PIN_BUBBLE_HWND)
}

/// The standing pin's menu window of this run, or `0` where none (`PIN_MENU_HWND`; `the_pin_block`
/// first, then the other asked blocks).
pub(crate) fn the_menu_window() -> isize {
    a_window_of_the_pin(&PIN_MENU_HWND)
}

/// Per-block fingerprint of the file a pin has been asked for and is not showing yet, or `0` for none.
///
/// WHY a hash: the Explorer hook asks this on every pick it offers and may neither allocate nor wait
/// on a lock, so a `PathBuf` cannot cross; both sides hash with `fingerprint_of` and compare. Its use
/// is one press: a press on the file the pin is already on its way to is not another pick — read as
/// one it restarts the swap the pin is waiting on (`src/ui/preview_window/requests.rs::update_pinned_preview`,
/// `src/ui/preview_window/pin_install.rs::note_the_pin_file_in_flight`).
/// GOTCHA: two spellings of one file (case difference, short name) hash apart and cost one press read
/// as a new pick; upgrade to a published path only if a user meets it.
pub(crate) static PIN_FILE_IN_FLIGHT: Fact<AtomicU64> = Fact::of(|facts| &facts.pin_file_in_flight);

/// Set the in-flight file fingerprint in the serving block (`None` -> `0`; see `PIN_FILE_IN_FLIGHT`).
pub(crate) fn publish_the_pin_file_in_flight(path: Option<&Path>) {
    PIN_FILE_IN_FLIGHT.store(path.map_or(0, fingerprint_of), Ordering::Release);
}

/// Whether `path` is the file the standing pin is already on its way to (see `PIN_FILE_IN_FLIGHT`).
///
/// CONTRACT: asked of `the_pin_block()` only — the fingerprint belongs to the pin's own window; a
/// block with no pin up that kept one would otherwise refuse every pick of that file in silence.
pub(crate) fn pin_is_on_its_way_to(path: &Path) -> bool {
    let wanted = fingerprint_of(path);

    the_pin_block()
        .is_some_and(|block| PIN_FILE_IN_FLIGHT.in_block(block).load(Ordering::Acquire) == wanted)
}

/// Per-block window handle: the window the pin is to be put behind, published by the press road and
/// consumed by the viewer holding the pin; `0` = nothing asked (see `ask_the_pin_to_go_behind`).
///
/// WHY it crosses: the mouse hook watches presses and knows the window the user pressed in, but only
/// the viewer that owns the pin window can lower it
/// (`src/ui/preview_window/pin_lifecycle.rs::lower_pinned_preview`).
pub(crate) static PIN_BEHIND_ASK: Fact<AtomicIsize> = Fact::of(|facts| &facts.pin_behind_ask);

/// Ask the pin to put itself behind `window` (the top-level frame the press landed in), from any
/// thread or hook (see `PIN_BEHIND_ASK`).
///
/// CONTRACT: `window` comes from `src/shell/wheel_input.rs::note_a_press_on`
/// (`src/shell/window_classes.rs::the_frame_of`), and is written into every asked block because a
/// pin is one window of the run's wherever it stands. The preview loop takes it every tick
/// (`take_the_pin_behind_ask`) and acts only where `pinned()`
/// (`src/ui/preview_window/event_loop.rs` -> `lower_pinned_preview`); a viewer with no pin spends it
/// and puts nothing anywhere.
pub(crate) fn ask_the_pin_to_go_behind(window: isize) {
    ask_the_pin_to_go_behind_in(asked_blocks(), window);
}

/// Write the behind-ask into every block in `blocks` (see `ask_the_pin_to_go_behind`).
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

/// Take the window the pin was last asked to go behind, or `None` where none was asked (`0` is the
/// none sentinel; see `ask_the_pin_to_go_behind`).
///
/// CONTRACT: swaps this process's serving block's `PIN_BEHIND_ASK` to `0`. Called every tick by the
/// preview loop (`src/ui/preview_window/event_loop.rs`); only the viewer holding the pin acts on it,
/// so two windows of a run standing cannot take each other's asks.
pub(crate) fn take_the_pin_behind_ask() -> Option<isize> {
    let window = PIN_BEHIND_ASK.swap(0, Ordering::AcqRel);

    (window != 0).then_some(window)
}

/// Publish the file the standing pin is showing, or `None` where no pin is up.
///
/// WHY a raw name: the Explorer hook compares the picked file against the pinned one to tell an
/// update from a fresh install (`src/ui/preview_window/requests.rs::update_pinned_preview`), so it needs
/// the path itself, not a hash.
/// Written to the serving block as a seqlock: `SEAM_PIN_PATH_UNITS` UTF-16 code units in `pin_path`,
/// the unit count in `pin_path_len`, and `pin_path_writing` bumped odd before the write and even
/// after so `a_pinned_path_and_writing_of` can tell a whole read from a torn one.
/// UNIT: UTF-16 code units (`OsStr::encode_wide`); `len == 0` = no path.
/// GOTCHA: a path longer than `SEAM_PIN_PATH_UNITS` is published as no path (the update road is off
/// for that pin); a detached window publishes nothing (`src/app/detach.rs::is_detached`).
pub(crate) fn publish_the_pinned_path(path: Option<&Path>) {
    // A detached window publishes none of the tray's: `pin_detach` already published `None`, and a
    // file swapped into the window afterwards must not republish it (see `src/app/detach.rs::is_detached`).
    if crate::app::detach::is_detached() {
        return;
    }

    let facts = the_serving_facts();
    // ORDER: first bump makes the count odd for the whole write, closing bump makes it even and
    // releases slots/len; readers retry while odd or changed (see `a_pinned_path_and_writing_of`).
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

/// The file the standing pin is showing as published by `publish_the_pinned_path`, or `None` where
/// no pin is up or the name was mid-write on every retry.
///
/// CONTRACT: asked of `the_pin_block()` only — a name belongs to the window holding the pin, and a
/// detached window publishes no name of the tray's (`src/app/detach.rs::is_detached`).
pub(crate) fn pinned_path() -> Option<PathBuf> {
    the_pin_block()
        .and_then(a_pinned_path_and_writing_of)
        .and_then(|(_, path)| path)
}

/// Caches the file the pin is showing for callers that ask every tick: `refresh` decodes a new
/// `PathBuf` only when the pin's block or its seqlock write count changed, so an unchanged path
/// costs a write-count load and a comparison, not an allocation (see `pinned_path`,
/// `publish_the_pinned_path`).
/// XREF: `src/shell/explorer_hook/main_loop.rs` (`pinned_path_reader`).
#[derive(Default)]
pub(crate) struct PinnedPathReader {
    seen: Option<(usize, u32)>,
    path: Option<PathBuf>,
}

impl PinnedPathReader {
    /// Refresh from `the_pin_block()`, keeping the decoded name while the block and write count are
    /// unchanged (see `PinnedPathReader`).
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
                // GOTCHA: a writer held the seqlock odd for every retry: report nothing this tick
                // and re-read on the next.
                self.seen = None;
                self.path = None;
            }
        }
    }

    /// The file from the last `refresh`, or `None` where no pin is up or the name was mid-write.
    pub(crate) fn current(&self) -> Option<&Path> {
        self.path.as_deref()
    }

    /// Drop the cached name (block and write count) so the next `refresh` re-reads the seam.
    pub(crate) fn invalidate(&mut self) {
        self.seen = None;
        self.path = None;
    }
}

/// Retry bound for seqlock readers under concurrent writes (`a_pinned_path_and_writing_of`,
/// `take_pointer_file_from`); on exhaustion they answer nothing.
const SEQLOCK_MAX_ATTEMPTS: usize = 64;

fn seqlock_backoff(attempt: usize) {
    if attempt & 7 == 7 {
        std::thread::yield_now();
    } else {
        std::hint::spin_loop();
    }
}

/// Read the seqlock path of `facts`: the name and the even write count the whole read was made at
/// (`(count, None)` for an empty or overlong name), retrying up to `SEQLOCK_MAX_ATTEMPTS`; `None`
/// only where every attempt saw a writer mid-update (see `a_pinned_path_of`).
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

/// Test-only wrapper: the name alone from `a_pinned_path_and_writing_of` (see `SEQLOCK_MAX_ATTEMPTS`).
#[cfg(test)]
fn a_pinned_path_of(facts: &ViewerFacts) -> Option<PathBuf> {
    a_pinned_path_and_writing_of(facts).and_then(|(_, path)| path)
}

/// Publish the file under the pointer for a cold pin press, or `None` where the pointer is on no
/// file (see `take_the_pointer_file`).
///
/// CONTRACT: written to the serving block as a seqlock like `publish_the_pinned_path`, with its own
/// buffers (`pointer_path`, `pointer_path_len`, `pointer_path_writing`; `SEAM_POINTER_PATH_UNITS`
/// UTF-16 code units). WHY it crosses: the hook counts the press and has no window or media; the
/// viewer resolves the pin from this name, and it is taken rather than read on the far side so a
/// stale name can never be pinned twice.
/// GOTCHA: a path longer than `SEAM_POINTER_PATH_UNITS` is published as no path — a press that does
/// nothing rather than one that pins another file's name.
pub(crate) fn publish_the_pointer_file(path: Option<&Path>) {
    let facts = the_serving_facts();
    // ORDER: bump odd before the write, even after, as `publish_the_pinned_path`; readers take
    // nothing while the count is odd or moved.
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

/// Take the file under the pointer from the serving block: `None` where there is none or the name
/// was mid-write (see `publish_the_pointer_file`).
///
/// INVARIANT: destructive take — `pointer_path_len` is cleared (via `compare_exchange`, only if it
/// still equals our read, so a concurrent newer publish is not erased) so a stale name can never be
/// pinned twice. The hook publishes on the tick a press was counted and the preview loop reads on
/// its own tick (`src/ui/preview_window/pin_install.rs::take_the_cold_pins_file`); an ask already
/// answered is not answered again.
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

        // INVARIANT: clear len only if it still equals our read, so a concurrent newer publish is not erased.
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

/// Hash of `path` used on both sides of `PIN_FILE_IN_FLIGHT` so publisher and asker agree.
///
/// GOTCHA: `DefaultHasher::new()` is fixed-key (not `RandomState`), so both processes get the same
/// value; `.max(1)` reserves `0` = "nothing in flight" (a 0 hash becomes 1), so an empty in-flight
/// slot can never match a real path — a false match would drop every pick of that file.
fn fingerprint_of(path: &Path) -> u64 {
    use std::hash::{Hash, Hasher};

    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    path.hash(&mut hasher);
    hasher.finish().max(1)
}

/// A screen box published as one 64-bit atomic (`left | top << 16 | right << 32 | bottom << 48`,
/// signed `i16` per edge) and read lock-free; `NO_REGION` = no box.
///
/// WHY packed: `src/shell/wheel_input.rs::wheel_hook_proc` runs inside a system-wide hook callback
/// that every wheel message on the desktop waits on, and a box read half from one publish and half
/// from the next could claim a notch over no preview or refuse one over a preview. Edges are Windows
/// screen coordinates, which fit signed 16 bits; a box with an edge outside `i16` is published as no
/// box, which loses a notch and never claims one twice.
///
/// It is a handle over that word rather than the word itself, for the reason a `Fact` is (see
/// `ViewerFacts`): the packing below is this type's, and where the packed word lives is a block's.
pub(crate) struct PublishedRegion {
    home: fn(&'static ViewerFacts) -> &'static AtomicU64,
    /// Whether the wheel hook scans this region: one of the wheel-claimable boxes
    /// (`of_wheel_region`, `ViewerFacts::a_wheel_region_is_published`).
    wheel: bool,
}

/// `PublishedRegion` sentinel for "no box": `u64::MAX`, which `unpack_a_box` maps to `None` (its
/// edges would decode to `(-1, -1, -1, -1)`, an empty box no point is inside), so a real box that
/// happened to pack to this answers the same way.
const NO_REGION: u64 = u64::MAX;

impl PublishedRegion {
    const fn of(home: fn(&'static ViewerFacts) -> &'static AtomicU64) -> Self {
        Self { home, wheel: false }
    }

    const fn of_wheel_region(home: fn(&'static ViewerFacts) -> &'static AtomicU64) -> Self {
        Self { home, wheel: true }
    }

    /// This box's word in the block the hovers are served from (see `the_serving_facts`).
    fn cell(&self) -> &'static AtomicU64 {
        (self.home)(the_serving_facts())
    }

    /// Publish `region` whole, or withdraw the box where there is none. For a wheel region whose
    /// packed word changed, also updates the serving block's bit in `SeamFacts::wheel_region_blocks`
    /// (`sync_wheel_region_bit_for`).
    pub(crate) fn publish(&self, region: Option<(i32, i32, i32, i32)>) {
        let packed = pack_a_box(region);
        let previous = self.cell().swap(packed, Ordering::AcqRel);
        if self.wheel && previous != packed {
            sync_wheel_region_bit_for(the_serving_facts());
        }
    }

    /// The box as last published, or `None` where there is none.
    pub(crate) fn get(&self) -> Option<(i32, i32, i32, i32)> {
        unpack_a_box(self.cell().load(Ordering::Acquire))
    }

    /// This box's word, in the block `block` is (see `Fact::in_block`).
    pub(crate) fn in_block(&self, block: &'static ViewerFacts) -> &'static AtomicU64 {
        (self.home)(block)
    }

    /// The asked block whose copy of this box contains `point`, if any: the window a notch turned
    /// at `point` was over, and the block the notch is counted into (`src/shell/wheel_input.rs`).
    ///
    /// CONTRACT: the block is answered rather than the box because the window and the count are one
    /// answer: a notch over a detached pin belongs to that window's block, and a fresh viewer beside
    /// it publishes no box over the point.
    pub(crate) fn the_block_over(&self, point: (i32, i32)) -> Option<&'static ViewerFacts> {
        let (x, y) = point;

        asked_blocks().iter().flatten().copied().find(|block| {
            unpack_a_box((self.home)(block).load(Ordering::Acquire)).is_some_and(
                |(left, top, right, bottom)| x >= left && x < right && y >= top && y < bottom,
            )
        })
    }
}

/// Recompute the run's `wheel_region_blocks` bit for `block` (its index in `SeamFacts::viewers`,
/// matched by pointer) from `ViewerFacts::a_wheel_region_is_published`. Called after a wheel region
/// changes (`PublishedRegion::publish`) and on block reset (`ViewerFacts::reset`); a block not in
/// this run's viewers is ignored.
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

/// Whether any block's `SeamFacts::wheel_region_blocks` bit is set: the wheel hook's one-load gate
/// before it scans blocks × wheel regions for a notch (see `src/shell/wheel_input.rs::wheel_hook_proc`).
pub(crate) fn a_wheel_region_is_published() -> bool {
    the_run_facts().wheel_region_blocks.load(Ordering::Acquire) != 0
}

/// `region` packed into `PublishedRegion`'s word (signed `i16` per edge: left, top, right, bottom;
/// low to high), or `NO_REGION` where any edge is outside `i16` or there is no region.
fn pack_a_box(region: Option<(i32, i32, i32, i32)>) -> u64 {
    region
        .and_then(|(left, top, right, bottom)| {
            let edge = |value: i32| i16::try_from(value).ok().map(|value| value as u16 as u64);
            Some(edge(left)? | edge(top)? << 16 | edge(right)? << 32 | edge(bottom)? << 48)
        })
        .unwrap_or(NO_REGION)
}

/// The box `packed` holds, or `None` for `NO_REGION`.
fn unpack_a_box(packed: u64) -> Option<(i32, i32, i32, i32)> {
    if packed == NO_REGION {
        return None;
    }

    let edge = |shift: u32| ((packed >> shift) as u16 as i16) as i32;
    Some((edge(0), edge(16), edge(32), edge(48)))
}

/// Wheel region of a pin's volume control: the open popup's panel plus the button it hangs from, or
/// just the button while closed (`src/ui/preview_window/pin_input.rs::publish_pin_volume_region`,
/// cleared with the pin). Asked first in the wheel hook.
pub(crate) static PIN_VOLUME_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_volume_region);

/// Wheel region of a pin's pace (FPS) control: the open popup's panel unioned with its button, or
/// just the button while closed (`src/ui/preview_window/pin_input.rs::publish_pin_fps_region`).
///
/// ORDER: asked before `PIN_ZOOM_REGION` in `src/shell/wheel_input.rs::wheel_hook_proc` — that order
/// is the whole lockout, because `PIN_ZOOM_REGION` covers the whole pin box (panel included), so a
/// notch over a panel floating on the picture is the pace's and never the zoom's.
pub(crate) static PIN_FPS_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_fps_region);

/// Wheel region of a scrollable text preview: the preview's own box (not the hover's hold journey),
/// or the pinned window's box when the pinned preview is a page; published only while scrollable
/// (`src/ui/preview_window/pointer.rs::publish_text_wheel_boxes`).
pub(crate) static TEXT_SCROLL_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.text_scroll_region);

/// Wheel region of a pinned text page: the pinned window's box, published for any text page with
/// `holding && pinned` (`src/ui/preview_window/pointer.rs::publish_text_wheel_boxes`), scrollable
/// or not. `src/shell/wheel_input.rs::wheel_hook_proc` checks `TEXT_SCROLL_REGION` first; `Ctrl`
/// over either region feeds `PIN_TEXT_SIZE_DELTA`, the page's own size rather than its place
/// (`src/ui/preview_window/pointer.rs::text_size_after_notches`).
pub(crate) static TEXT_SIZE_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.text_size_region);

/// Wheel region of a pin the wheel zooms (a picture or a page; not a model, sound card, engine
/// window or bubble): the pin's whole window box, published only where `pin_zoom_view` answers
/// (`src/ui/preview_window/pin_model.rs::pin_zoom_keep_alive_try`, cleared on pin end).
pub(crate) static PIN_ZOOM_REGION: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_zoom_region);

/// Wheel region of a pinned model: the content band the model is drawn in (`pin.content`, not the
/// whole window); a notch over it is posted to the f3d engine's own camera zoom
/// (`src/ui/preview_window/f3d_player.rs::post_a_notch_to_the_model`).
pub(crate) static MODELS_BAND: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.models_band);

/// Wheel region of a pinned sound's open playlist band under its card: a notch over it steps the
/// playlist rows (`PIN_PLAYLIST_DELTA`), not the card zoom
/// (`src/ui/preview_window/pin_playlist.rs::pin_playlist_keep_alive_try`).
pub(crate) static PIN_PLAYLIST_BAND: PublishedRegion =
    PublishedRegion::of_wheel_region(|facts| &facts.pin_playlist_band);

/// The box the pin's window stands in (a non-wheel region, `of` not `of_wheel_region`), published
/// once per preview tick and cleared on pin end (`src/ui/preview_window/event_loop.rs`,
/// `src/ui/preview_window/pin_window.rs::end_pin`); read by the Explorer hook's press reads and pin
/// layout: a press inside it is the pin's own whatever is under the point, and a pin dragged by a
/// hand that did not move is a box that changed (see `preview_window_rect`,
/// `src/ui/preview_window/pin_chrome_layout.rs`).
pub(crate) static PIN_WINDOW_BOX: PublishedRegion =
    PublishedRegion::of(|facts| &facts.pin_window_box);

/// The box the standing pin's window stands in, or `None` where no pin is up (`PIN_WINDOW_BOX`).
///
/// WHY published: the pin window may belong to another process, and a handle belongs to the process
/// that created it — the hook needs the box, not the handle.
/// ORDER: `the_pin_block()` answers alone where a `PIN_UP` block exists, so a stale box in a block
/// with no pin up (a viewer that left the ring with its detached window, or whose pin ended) cannot
/// shadow the standing pin. Only with no `PIN_UP` block (a detached viewer's own hook, or a
/// single-process hover) are the other asked blocks scanned.
pub(crate) fn preview_window_rect() -> Option<(i32, i32, i32, i32)> {
    if let Some(block) = the_pin_block() {
        return unpack_a_box(PIN_WINDOW_BOX.in_block(block).load(Ordering::Acquire));
    }

    asked_blocks()
        .iter()
        .flatten()
        .find_map(|block| unpack_a_box(PIN_WINDOW_BOX.in_block(block).load(Ordering::Acquire)))
}

/// Per-block wheel notch count and last notch point for a pinned model, handed to the f3d engine.
///
/// INVARIANT: a value rather than a message — a notch is counted inside
/// `src/shell/wheel_input.rs::wheel_hook_proc`, the system-wide mouse callback every mouse message
/// on the desktop waits on, so only atomics may be touched there (a channel send would be a lock and
/// an allocation on that path).
/// UNIT: `MODELS_NOTCHES` is a signed notch count; `MODELS_NOTCH_POINT` packs the screen point as
/// two signed 16-bit fields (`x as u16 | y as u16 << 16`). The count is exact; the point is the last
/// notch's and is only used to clamp the notch into the engine client, so a point paired with a
/// slightly earlier notch answers the same way.
pub(crate) static MODELS_NOTCHES: Fact<AtomicI32> = Fact::of(|facts| &facts.models_notches);
pub(crate) static MODELS_NOTCH_POINT: Fact<AtomicU64> = Fact::of(|facts| &facts.models_notch_point);

/// Hand `notches` turned at screen point `(x, y)` over a pinned model's band to the model, in `block`
/// (the block whose band the notch was over: `src/shell/wheel_input.rs` -> `the_block_over`).
///
/// CONTRACT: stores the point, adds the count, wakes the preview loop (`wake_preview_loop`); the
/// engine window and its client mapping are asked on the loop's own thread
/// (`src/ui/preview_window/event_loop.rs::take_the_models_notch`), because f3d's wheel is its
/// camera's zoom and nothing of this app's.
pub(crate) fn post_a_notch_to_the_model(block: &'static ViewerFacts, x: i32, y: i32, notches: i32) {
    let (Ok(x), Ok(y)) = (i16::try_from(x), i16::try_from(y)) else {
        // GOTCHA: a point outside `i16` names no screen: the band was read off the same desktop, so
        // this is a display that moved between the two readings rather than a notch to post.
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

/// Take the model notches waiting in the serving block and the point of the last one, or `None`
/// where none wait (`MODELS_NOTCHES` swapped to `0`, then `MODELS_NOTCH_POINT` loaded).
pub(crate) fn take_the_models_notch() -> Option<((i32, i32), i32)> {
    let notches = MODELS_NOTCHES.swap(0, Ordering::AcqRel);
    if notches == 0 {
        return None;
    }

    let point = MODELS_NOTCH_POINT.load(Ordering::Acquire);
    let edge = |shift: u32| ((point >> shift) as u16 as i16) as i32;
    Some(((edge(0), edge(16)), notches))
}

/// Run-wide monotonic number of the last pin-key press counted (see `note_a_pin_press_at`).
///
/// WHY a number beside `PIN_PRESSES`: the preview loop swaps `PIN_PRESSES` to `0` as it drains, so
/// the count cannot say whether a drained press was answered. A press drained before the Explorer
/// hook has named the file under the pointer has nothing to pin; the hook counts the press beside
/// this number and records the number it answered (`PIN_PRESS_ANSWERED_SEQ`). The loop waits for an
/// answer covering the press it took and requeues it (`requeue_presses`) instead of spending it on
/// an empty pointer file.
pub(crate) static PIN_PRESS_SEQ: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_seq);

/// Run-wide: the last `PIN_PRESS_SEQ` the Explorer hook answered with the pointer's file
/// (`note_pin_press_answered`).
pub(crate) static PIN_PRESS_ANSWERED_SEQ: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.pin_press_answered_seq);

/// Press-time snapshot of the last counted pin-key press, written before `PIN_PRESS_SEQ` is bumped
/// and read by `pin_press_snapshot` after an `Acquire` load of that number (`note_a_pin_press_at`).
/// `PIN_PRESS_KEYBOARD_LAST`: keyboard was the last action (`keyboard_was_the_last_action`);
/// `PIN_PRESS_EXPLORER_FG`: a supported listing was in front;
/// `PIN_PRESS_POINT`: `pack_point` (x in the low 32 bits, y in the high 32 bits);
/// `PIN_PRESS_WHEEL_TICK`: `wheel_ticks_seen()` at the press;
/// `PIN_PRESS_HAS_SNAPSHOT`: a snapshot is valid (`false` before the first counted press).
static PIN_PRESS_KEYBOARD_LAST: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_keyboard_last);
static PIN_PRESS_EXPLORER_FG: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_explorer_fg);
static PIN_PRESS_POINT: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_point);
static PIN_PRESS_WHEEL_TICK: RunFact<AtomicU64> = RunFact::of(|facts| &facts.pin_press_wheel_tick);
static PIN_PRESS_HAS_SNAPSHOT: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.pin_press_has_snapshot);

/// Fields of the last pick click the mouse hook counted, written before `CLICK_TICKET` is bumped
/// (`note_a_click`, `src/shell/wheel_input.rs`): `CLICK_TICKET` monotonic count; `CLICK_POINT`
/// packed by `pack_point` (x low 32 bits, y high 32 bits); `CLICK_OUTSIDE_OURS` whether the click
/// landed outside this app's own windows.
static CLICK_TICKET: RunFact<AtomicU64> = RunFact::of(|facts| &facts.click_ticket);
static CLICK_POINT: RunFact<AtomicU64> = RunFact::of(|facts| &facts.click_point);
static CLICK_OUTSIDE_OURS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.click_outside_ours);

/// Per-block count of pin-key presses seen since this block was last drained.
///
/// CONTRACT: the tray's keyboard hook counts a key press into every live block
/// (`count_a_pin_press_in` / `note_a_pin_press_at` from `src/shell/key_input.rs::key_hook_proc`),
/// because the press is the run's and what it means is each window's own: a hover raises a pin, the
/// bubble brings the pin back. Both low-level hooks count: the keyboard hook for the key, the mouse
/// hook for `mouse3`..`mouse5` (`src/shell/key_input.rs::note_mouse_button`,
/// `src/shell/wheel_input.rs`), the latter into its own serving block. The preview loop drains it
/// once per tick (`take_presses`, `src/ui/preview_window/event_loop.rs`).
pub(crate) static PIN_PRESSES: Fact<AtomicU32> = Fact::of(|facts| &facts.pin_presses);

/// Run-wide count of preview-shortcut (`toggle_key`) presses not yet consumed by a preview loop.
///
/// CONTRACT: counted globally by the keyboard and mouse hooks (`src/shell/key_input.rs::note_toggle_edge`,
/// `note_toggle_mouse_button`) into the run's own facts, not a block: the setting a press turns is one
/// setting, and a count per block would let each standing preview loop flip it. Drained one claimed
/// press at a time in `src/ui/preview_window/event_loop.rs` (see `preview_toggle_presses_pending`,
/// `claim_one_preview_toggle_press`).
pub(crate) static TOGGLE_PRESSES: RunFact<AtomicU32> = RunFact::of(|facts| &facts.toggle_presses);

/// Run-wide count of wheel notches no preview claimed, counted by the run's one wheel hook.
///
/// WHY run-wide: the wheel hook lives in a viewer process (a low-level hook is a process's own),
/// while the loop that re-resolves the item under a parked pointer after a scroll is the tray's
/// (`src/shell/wheel_input.rs`, `src/shell/explorer_hook/main_loop.rs`); a count beside the hook
/// would be invisible to the other process. Written by whichever process holds the hook
/// (`count_a_wheel_notch`), read by `wheel_ticks_seen`.
pub(crate) static WHEEL_TICKS: RunFact<AtomicU64> = RunFact::of(|facts| &facts.wheel_ticks);

/// Run-wide flag: the Explorer hook loop is in its idle backoff wait (`HOOK_IDLE_BACKOFF_MS`).
///
/// WHY run-wide: the mouse hook lives in a viewer process while the backed-off loop is the tray's
/// (`src/shell/explorer_hook/main_loop.rs::run_explorer_hook`), so the hook clears the flag and
/// wakes the loop through `wake_tray`. Only the first edge that finds it set signals the event; the
/// swap that clears it is what keeps every mouse pixel from calling `SetEvent`.
pub(crate) static HOOK_IDLE_BACKED_OFF: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.hook_idle_backed_off);

/// Publish that the Explorer hook is entering or leaving its idle backoff wait (`HOOK_IDLE_BACKED_OFF`).
pub(crate) fn set_hook_idle_backed_off(backed_off: bool) {
    HOOK_IDLE_BACKED_OFF.store(backed_off, Ordering::Release);
}

/// Clear `HOOK_IDLE_BACKED_OFF`, answering whether it had been set (`src/shell/explorer_hook/main_loop.rs`).
pub(crate) fn clear_hook_idle_backed_off() -> bool {
    HOOK_IDLE_BACKED_OFF.swap(false, Ordering::AcqRel)
}

/// Whether `HOOK_IDLE_BACKED_OFF` is currently set.
pub(crate) fn the_hook_is_idle_backed_off() -> bool {
    HOOK_IDLE_BACKED_OFF.load(Ordering::Acquire)
}

/// Wake the backed-off Explorer hook: if `HOOK_IDLE_BACKED_OFF` is set, clear it and `wake_tray`
/// only when this call cleared it. Called from the mouse and keyboard hooks
/// (`src/shell/wheel_input.rs`, `src/shell/key_input.rs`), so an active hook pays one load.
pub(crate) fn wake_the_hook_if_idle_backed_off() {
    if !the_hook_is_idle_backed_off() {
        return;
    }
    if clear_hook_idle_backed_off() {
        wake_tray();
    }
}

/// Count one unclaimed wheel notch in the run's `WHEEL_TICKS`.
pub(crate) fn count_a_wheel_notch() {
    WHEEL_TICKS.fetch_add(1, Ordering::Relaxed);
}

/// Wheel notches the run's hook has seen so far (`WHEEL_TICKS`).
pub(crate) fn wheel_ticks_seen() -> u64 {
    WHEEL_TICKS.load(Ordering::Relaxed)
}

/// Run-wide monotonic ticket counter for input actions; each action takes `fetch_add(1) + 1`, so
/// tickets start at 1 (`note_a_keyboard_navigation_action`, `note_a_mouse_action`).
pub(crate) static INPUT_ACTION_TICKET: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.input_action_ticket);

/// The ticket of the last keyboard navigation action over a listing (`note_a_keyboard_navigation_action`).
pub(crate) static LAST_KEYBOARD_ACTION: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_keyboard_action);

/// The ticket of the last mouse action (`note_a_mouse_action`).
pub(crate) static LAST_MOUSE_ACTION: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_mouse_action);

/// The ticket of the last selection/focus change a listing reported after applying input
/// (`note_a_listing_selection_event`, `src/shell/explorer_hook/selection_events.rs`); `0` = none yet.
pub(crate) static SELECTION_EVENT_TICKET: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.selection_event_ticket);

/// Note a keyboard navigation action over a listing: an arrow, Home/End/PageUp/PageDown or a
/// type-ahead character typed while a supported listing is in front (`is_navigation_or_typeahead_key`,
/// `src/shell/key_input.rs::key_hook_proc`); the pin key's own main key is excluded.
///
/// WHY run-wide: it is one hand, and the cold-pin road asks which hand moved last whichever process
/// holds the keyboard hook (see `the_last_action_is_the_keyboard`).
pub(crate) fn note_a_keyboard_navigation_action() {
    let n = INPUT_ACTION_TICKET.fetch_add(1, Ordering::Relaxed) + 1;
    LAST_KEYBOARD_ACTION.store(n, Ordering::Release);
}

/// Note a mouse action: an unclaimed wheel notch, a middle/extra-button press not bound as the pin
/// key (`src/shell/wheel_input.rs::wheel_hook_proc`), or a pointer move past the keyboard tolerance
/// (`note_a_pointer_move`).
pub(crate) fn note_a_mouse_action() {
    let n = INPUT_ACTION_TICKET.fetch_add(1, Ordering::Relaxed) + 1;
    LAST_MOUSE_ACTION.store(n, Ordering::Release);
}

/// The ticket of the last keyboard navigation action (`note_a_keyboard_navigation_action`).
pub(crate) fn last_keyboard_action() -> u64 {
    LAST_KEYBOARD_ACTION.load(Ordering::Acquire)
}

/// The ticket of the last mouse action (`note_a_mouse_action`).
pub(crate) fn last_mouse_action() -> u64 {
    LAST_MOUSE_ACTION.load(Ordering::Acquire)
}

/// Note a selection/focus change a listing reported after applying input: Explorer's view raises
/// this once its selection has moved to the item a key or click named, so a tick that reads the
/// selection sees the landed file (`src/shell/explorer_hook/selection_events.rs`).
pub(crate) fn note_a_listing_selection_event() {
    SELECTION_EVENT_TICKET.fetch_add(1, Ordering::Release);
}

/// The ticket of the last selection/focus change a listing reported (`note_a_listing_selection_event`).
pub(crate) fn selection_event_ticket() -> u64 {
    SELECTION_EVENT_TICKET.load(Ordering::Acquire)
}

/// Whether the keyboard moved after the mouse from the two tickets: `kb > mouse`. Both `0` (no action
/// seen yet) answers `false` — the mouse's screen by default.
pub(crate) fn the_last_action_is_the_keyboard(kb: u64, mouse: u64) -> bool {
    kb > mouse
}

/// Whether the last action the run saw was the keyboard's (`last_keyboard_action()` vs
/// `last_mouse_action()`).
pub(crate) fn keyboard_was_the_last_action() -> bool {
    the_last_action_is_the_keyboard(last_keyboard_action(), last_mouse_action())
}

/// Take all pin-key presses queued in the serving block (`PIN_PRESSES` swapped to `0`).
pub(crate) fn take_presses() -> u32 {
    PIN_PRESSES.swap(0, Ordering::AcqRel)
}

/// The number of the last pin-key press counted (`PIN_PRESS_SEQ`).
pub(crate) fn pin_press_seq() -> u64 {
    PIN_PRESS_SEQ.load(Ordering::Acquire)
}

/// The last pin-key press number the Explorer hook answered with the pointer's file
/// (`PIN_PRESS_ANSWERED_SEQ`).
pub(crate) fn pin_press_answered_seq() -> u64 {
    PIN_PRESS_ANSWERED_SEQ.load(Ordering::Acquire)
}

/// Record that the Explorer hook answered press `seq` with the pointer's file
/// (`PIN_PRESS_ANSWERED_SEQ`).
pub(crate) fn note_pin_press_answered(seq: u64) {
    PIN_PRESS_ANSWERED_SEQ.store(seq, Ordering::Release);
}

/// Put `count` drained pin-key presses back on the serving block's `PIN_PRESSES` count.
///
/// CONTRACT: the preview loop took the press before the Explorer hook had answered it with a file
/// (`pin_press_answered_seq() < press_seq`), so it requeues the press instead of spending it on an
/// empty pointer file; the hook's answer wakes the loop to take it again (see `PIN_PRESS_SEQ`).
pub(crate) fn requeue_presses(count: u32) {
    PIN_PRESSES.fetch_add(count, Ordering::AcqRel);
}

/// Whether a pin-key press has been counted in the serving block and not yet drained
/// (`PIN_PRESSES != 0`).
///
/// The Explorer hook reads this beside `a_cold_pin_promotion_is_owed` before its held-back one-shot
/// hide (`src/shell/explorer_hook/main_loop.rs::a_hold_back_hide_is_taken`): a press counted between
/// two viewer ticks has not raised its synthetic hover or published the owed promotion yet, so the
/// viewer still has to answer it and the hook must not hide over it.
pub(crate) fn a_pin_press_is_undrained() -> bool {
    PIN_PRESSES.load(Ordering::Acquire) != 0
}

/// Preview-shortcut presses counted and not yet consumed (`TOGGLE_PRESSES`).
///
/// The drain in `src/ui/preview_window/event_loop.rs` bounds its pass by this count and claims each
/// press one at a time (`claim_one_preview_toggle_press`): swapping the whole count first lost every
/// press whose tray send found the ring full.
pub(crate) fn preview_toggle_presses_pending() -> u32 {
    TOGGLE_PRESSES.load(Ordering::Acquire)
}

/// Claim one counted preview-shortcut press: atomic decrement if non-zero, answering whether one was
/// claimed.
///
/// CONTRACT: one press goes to one claimant only — a second preview loop standing (a detached
/// window's) cannot claim the same press and send its message twice. The drain sends one
/// `TrayMessage::TogglePreviewEnabled` per claimed press and puts it back
/// (`requeue_one_preview_toggle_press`) where the send was not carried, so a press is spent only
/// once it is on its way to the tray and a failed send leaves it for the next tick.
pub(crate) fn claim_one_preview_toggle_press() -> bool {
    TOGGLE_PRESSES
        .fetch_update(Ordering::AcqRel, Ordering::Acquire, |pending| {
            (pending != 0).then_some(pending - 1)
        })
        .is_ok()
}

/// Put one claimed preview-shortcut press back (`TOGGLE_PRESSES += 1`; see `claim_one_preview_toggle_press`).
pub(crate) fn requeue_one_preview_toggle_press() {
    TOGGLE_PRESSES.fetch_add(1, Ordering::AcqRel);
}

/// Run-wide bit per pin-key chord slot: that chord's main key (or bound mouse button) is held.
///
/// CONTRACT: set/cleared by `note_key_edge` in the keyboard and mouse hooks
/// (`src/shell/key_input.rs`); a press counts only when its slot bit was 0 (`pin_first_press`), so a
/// repeat is not a press; `resync_pin_main_down` clears a bit whose release no hook saw. The preview
/// side reads `the_pin_key_is_down` as "the hand is still on the press that took this pin up": the
/// band a raise gives back is held while the key is down, with the grace beginning at release and
/// `A_PRESS_BAND_IS_HELD_FOR` bounding a release nothing saw (`src/ui/preview_window/event_loop.rs`,
/// `src/ui/preview_window/pin_lifecycle.rs`).
/// WHY run-wide: a hand is one hand across the processes.
pub(crate) static PIN_MAIN_DOWN: RunFact<AtomicU32> = RunFact::of(|facts| &facts.pin_main_down);

/// Whether any pin-key chord main key (a bound mouse button included) is held (`PIN_MAIN_DOWN != 0`).
pub(crate) fn the_pin_key_is_down() -> bool {
    PIN_MAIN_DOWN.load(Ordering::Acquire) != 0
}

/// Run-wide switch: previews in Common Item (browse) dialogs (`Preview Settings → General → Enable in
/// Browse Dialogs`; default `true`, `DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED`).
///
/// INVARIANT: this fact gates previews in a dialog;
/// `src/shell/window_classes.rs::file_dialog_class_matches` is class-only (`#32770` with the
/// name-field control id and a `DUIViewWndClassName`) and never reads the setting, because the
/// low-level hooks call it and a callback may not wait. Read directly by
/// `src/shell/explorer_hook/file_dialog.rs::dialog_item_path`, and through `a_listing_is_previewed`
/// by `src/shell/explorer_hook/window_state.rs::the_front_is_a_listing` and
/// `src/shell/explorer_hook/focus_items.rs::is_explorer_window`.
/// GOTCHA: a dialog is never `explorer_class_matches`, so off only turns dialogs back into
/// non-listings; folder windows are unaffected.
pub(crate) static BROWSE_DIALOG_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.browse_dialog_previews);

/// Publish the browse-dialog preview switch from config load
/// (`src/shell/explorer_hook/hook_session.rs`) or the tray toggle
/// (`src/shell/tray/commands/toggles.rs`) (see `BROWSE_DIALOG_PREVIEWS`).
pub(crate) fn publish_browse_dialog_previews(enabled: bool) {
    BROWSE_DIALOG_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published browse-dialog preview switch (see `BROWSE_DIALOG_PREVIEWS`).
pub(crate) fn browse_dialog_previews() -> bool {
    BROWSE_DIALOG_PREVIEWS.load(Ordering::Acquire)
}

/// Whether `hwnd` is a frame files are previewed in: Explorer folder (`explorer_class_matches`),
/// browse dialog (`BROWSE_DIALOG_PREVIEWS`), Everything results (`EVERYTHING_PREVIEWS`), Q-Dir
/// pane (`Q_DIR_PREVIEWS`), Arke (`ARKE_PREVIEWS`), rustyfiles (`RUSTYFILES_PREVIEWS`), other
/// GPUI app (`GPUI_APP_PREVIEWS`), or the desktop icon view (`desktop_listing_matches`).
///
/// INVARIANT: each switchable kind is its own class predicate gated by its own published
/// `AtomicBool`, so one switch off never silences another kind. WHY here and not in
/// `src/shell/window_classes.rs`: that module is class-only and runs inside low-level hook
/// callbacks (no locks); settings are read as lock-free published facts (`publish_*` from
/// `src/shell/explorer_hook/hook_session.rs`, `src/shell/tray/commands/toggles.rs`).
/// GOTCHA: Explorer and desktop arms have no setting; the desktop arm is `desktop_listing_matches`
/// (Progman/WorkerW frame with a visible `SHELLDLL_DefView`/`SysListView32` icon list), never
/// `explorer_class_matches`.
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

/// Dialog arm of `a_listing_is_previewed`: `browse_dialog_previews()` &&
/// `src/shell/window_classes.rs::file_dialog_class_matches(hwnd)`.
/// XREF: `src/shell/explorer_hook/shell_views.rs::item_window_of`,
/// `src/shell/explorer_hook/focus_items.rs::FocusedItemInfo::item_window`.
pub(crate) fn a_dialog_is_previewed(hwnd: HWND) -> bool {
    browse_dialog_previews() && crate::shell::window_classes::file_dialog_class_matches(hwnd)
}

/// Whether Everything's result window is a previewable listing (`Preview Settings → General →
/// Enable in Everything`; default `true`, `DEFAULT_EVERYTHING_PREVIEWS`), as a lock-free
/// `RunFact<AtomicBool>`.
///
/// INVARIANT: `src/shell/window_classes.rs::everything_class_matches` is class-only and never
/// reads the setting; only this fact gates previews (low-level callbacks cannot take the config
/// lock). Off, Everything behaves as before the feature; its frame is never
/// `explorer_class_matches`, so no folder window is silenced.
pub(crate) static EVERYTHING_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.everything_previews);

/// Publish the Everything preview switch to every lock-free road (see `EVERYTHING_PREVIEWS`).
pub(crate) fn publish_everything_previews(enabled: bool) {
    EVERYTHING_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published Everything preview switch (see `EVERYTHING_PREVIEWS`).
pub(crate) fn everything_previews() -> bool {
    EVERYTHING_PREVIEWS.load(Ordering::Acquire)
}

/// Everything arm of `a_listing_is_previewed`: `everything_previews()` &&
/// `src/shell/window_classes.rs::everything_class_matches(hwnd)`.
/// XREF: `src/shell/explorer_hook/everything.rs::the_everything_frame_of` (the only module that
/// reads Everything's rows; UIA hangs Everything).
pub(crate) fn an_everything_is_previewed(hwnd: HWND) -> bool {
    everything_previews() && crate::shell::window_classes::everything_class_matches(hwnd)
}

/// When the run last saw a hover/preview/pin event: `GetTickCount64` ms since machine start,
/// `0` = none recorded yet (answered as present, not away). `RunFact<AtomicU64>` shared so the
/// process that sees activity and the process keeping an engine warm read one value; `Instant` is
/// process-local and the wall clock can step.
/// XREF: `src/app/afk.rs::{note_activity, the_run_is_away}`; setting `Engine → Away Timer`.
pub(crate) static LAST_ACTIVITY_TICK_MS: RunFact<AtomicU64> =
    RunFact::of(|facts| &facts.last_activity_tick_ms);

/// Whether any viewer of the run has a document viewer window (`RhpPdfViewer`) on screen.
///
/// INVARIANT: run-scoped, not process-local: `src/engines/pdf_viewer.rs::a_documents_window` is
/// asked by the key hook (`src/shell/key_input.rs`), the Explorer hook
/// (`src/shell/explorer_hook/main_loop.rs`) and the wheel hook (`src/shell/wheel_input.rs`). A
/// process-local flag would read false in the tray and hooks would count/swallow keys in the
/// document's search box. One `AtomicBool` = one load on hook paths.
pub(crate) static A_DOCUMENT_VIEWER_IS_UP: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.document_viewer_up);

/// Publish whether a document viewer window is up anywhere in the run (see
/// `A_DOCUMENT_VIEWER_IS_UP`).
pub(crate) fn publish_a_document_viewer_is_up(up: bool) {
    A_DOCUMENT_VIEWER_IS_UP.store(up, Ordering::Release);
}

/// Whether a document viewer window is up anywhere in the run (see `A_DOCUMENT_VIEWER_IS_UP`).
pub(crate) fn a_document_viewer_is_up() -> bool {
    A_DOCUMENT_VIEWER_IS_UP.load(Ordering::Acquire)
}

/// Whether any viewer of the run may still have a player process: `VIDEO_PID` is nonzero or a
/// relaunch has one parked in `VIDEO_RETIREMENT` (see
/// `src/ui/preview_window/ffplay_window.rs::refresh_a_player_may_be_running`).
///
/// CONTRACT: `src/shell/explorer_hook/main_loop.rs` sends `PreviewMessage::KillStrayPlayer` only
/// while this is true (also needs no hover/pin up and `VIDEO_PROCESS_SWEEP_MS` elapsed), so a
/// desktop that never played pays one atomic load per tick instead of a message per second.
pub(crate) static A_PLAYER_MAY_BE_RUNNING: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.player_may_be_running);

/// Publish whether any viewer may have a player standing (see `A_PLAYER_MAY_BE_RUNNING`).
pub(crate) fn publish_a_player_may_be_running(may: bool) {
    A_PLAYER_MAY_BE_RUNNING.store(may, Ordering::Release);
}

/// Whether any viewer may have a player standing (see `A_PLAYER_MAY_BE_RUNNING`).
pub(crate) fn a_player_may_be_running() -> bool {
    A_PLAYER_MAY_BE_RUNNING.load(Ordering::Acquire)
}

/// Whether Q-Dir panes are previewable listings (`Preview Settings → General → Enable in Q-Dir`;
/// default `true`, `DEFAULT_Q_DIR_PREVIEWS`), as a lock-free `RunFact<AtomicBool>`.
///
/// INVARIANT: `src/shell/window_classes.rs::q_dir_class_matches` is class-only (ATL: + hex
/// address); only `a_q_dir_is_previewed` applies the setting. Off, Q-Dir's frame is not
/// `explorer_class_matches`, so no folder window is silenced.
pub(crate) static Q_DIR_PREVIEWS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.q_dir_previews);

/// Publish the Q-Dir preview switch to every lock-free road (see `Q_DIR_PREVIEWS`).
pub(crate) fn publish_q_dir_previews(enabled: bool) {
    Q_DIR_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published Q-Dir preview switch (see `Q_DIR_PREVIEWS`).
pub(crate) fn q_dir_previews() -> bool {
    Q_DIR_PREVIEWS.load(Ordering::Acquire)
}

/// Q-Dir arm of `a_listing_is_previewed`: `q_dir_previews()` &&
/// `src/shell/window_classes.rs::q_dir_class_matches(hwnd)`.
/// XREF: `src/shell/explorer_hook/q_dir.rs` (the only module that reads Q-Dir's panes).
pub(crate) fn a_q_dir_is_previewed(hwnd: HWND) -> bool {
    q_dir_previews() && crate::shell::window_classes::q_dir_class_matches(hwnd)
}

/// Whether rustyfiles windows are previewable listings (`Preview Settings → General → Enable in
/// rustyfiles`; default `true`, `DEFAULT_RUSTYFILES_PREVIEWS`), as a lock-free
/// `RunFact<AtomicBool>`.
///
/// GOTCHA: rustyfiles draws in the stock GPUI class shared with Zed and every GPUI app, so the
/// class is not enough; the process image `rustyfiles.exe`
/// (`src/shell/window_classes.rs::window_process_image_matches`) distinguishes it. That lookup is `GetWindowThreadProcessId` + `OpenProcess` +
/// `QueryFullProcessImageNameW` into a fixed stack buffer + `CloseHandle` (no lock, no heap
/// allocation), so a low-level hook may ask it. Off, a rustyfiles window is treated as before the
/// feature.
pub(crate) static RUSTYFILES_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.rustyfiles_previews);

/// Publish the rustyfiles preview switch to every lock-free road (see `RUSTYFILES_PREVIEWS`).
pub(crate) fn publish_rustyfiles_previews(enabled: bool) {
    RUSTYFILES_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published rustyfiles preview switch (see `RUSTYFILES_PREVIEWS`).
pub(crate) fn rustyfiles_previews() -> bool {
    RUSTYFILES_PREVIEWS.load(Ordering::Acquire)
}

/// Rustyfiles arm of `a_listing_is_previewed`: `rustyfiles_previews()` &&
/// `src/shell/window_classes.rs::gpui_class_matches(hwnd)` && process image is `rustyfiles.exe`
/// (`src/shell/window_classes.rs::window_process_image_matches`).
pub(crate) fn a_rustyfiles_is_previewed(hwnd: HWND) -> bool {
    rustyfiles_previews()
        && crate::shell::window_classes::gpui_class_matches(hwnd)
        && crate::shell::window_classes::window_process_image_matches(hwnd, b"rustyfiles.exe")
}

/// Whether Arke windows are previewable listings (`Preview Settings → General → Enable in Arke`;
/// default `true`, `DEFAULT_ARKE_PREVIEWS`), as a lock-free `RunFact<AtomicBool>`.
///
/// Arke registers its own `ArkeWindow` class
/// (`src/shell/window_classes.rs::arke_class_matches` excludes `ArkeWindow.Popup`), so the class
/// is the whole class test; it is never `explorer_class_matches`.
pub(crate) static ARKE_PREVIEWS: RunFact<AtomicBool> = RunFact::of(|facts| &facts.arke_previews);

/// Publish the Arke preview switch to every lock-free road (see `ARKE_PREVIEWS`).
pub(crate) fn publish_arke_previews(enabled: bool) {
    ARKE_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published Arke preview switch (see `ARKE_PREVIEWS`).
pub(crate) fn arke_previews() -> bool {
    ARKE_PREVIEWS.load(Ordering::Acquire)
}

/// Arke arm of `a_listing_is_previewed`: `arke_previews()` &&
/// `src/shell/window_classes.rs::arke_class_matches(hwnd)`.
pub(crate) fn an_arke_is_previewed(hwnd: HWND) -> bool {
    arke_previews() && crate::shell::window_classes::arke_class_matches(hwnd)
}

/// Whether GPUI windows other than rustyfiles are previewable listings (`Preview Settings →
/// General → Enable in GPUI App`; default `false`, `DEFAULT_GPUI_APP_PREVIEWS`), as a lock-free
/// `RunFact<AtomicBool>`.
///
/// GOTCHA: the GPUI window class is shared by every GPUI program; this switch enables the
/// generic path reader only for GPUI windows whose process is not `rustyfiles.exe`. A window that
/// exposes no path answers nothing.
pub(crate) static GPUI_APP_PREVIEWS: RunFact<AtomicBool> =
    RunFact::of(|facts| &facts.gpui_app_previews);

/// Publish the GPUI-app preview switch to every lock-free road (see `GPUI_APP_PREVIEWS`).
pub(crate) fn publish_gpui_app_previews(enabled: bool) {
    GPUI_APP_PREVIEWS.store(enabled, Ordering::Release);
}

/// Last published GPUI-app preview switch (see `GPUI_APP_PREVIEWS`).
pub(crate) fn gpui_app_previews() -> bool {
    GPUI_APP_PREVIEWS.load(Ordering::Acquire)
}

/// GPUI-app arm of `a_listing_is_previewed`: `gpui_app_previews()` &&
/// `src/shell/window_classes.rs::gpui_class_matches(hwnd)` && process image is not
/// `rustyfiles.exe` (`src/shell/window_classes.rs::window_process_image_matches`).
pub(crate) fn a_gpui_app_is_previewed(hwnd: HWND) -> bool {
    gpui_app_previews()
        && crate::shell::window_classes::gpui_class_matches(hwnd)
        && !crate::shell::window_classes::window_process_image_matches(hwnd, b"rustyfiles.exe")
}

/// Pin-key virtual key -> command index table shared by the keyboard hook and the preview loop.
///
/// CONTRACT: indices are `PIN_KEY_PRESSES` counter slots (`PIN_COMMAND_COUNT` = 14); the loop
/// maps them back via `src/ui/preview_window/window_proc.rs::hook_pin_key_command`.
/// `src/shell/key_input.rs::key_hook_proc` reads `pin_key_command(vk)` to decide what to swallow
/// and count before `TranslateMessage` runs. The pin window answers through its own
/// `pinned_key_command(vk)` mapping; `src/ui/preview_window/tests/pin_input.rs::
/// the_hook_and_the_pin_window_answer_the_same_keys_the_same_way` guards that both agree.
/// GOTCHA: index 13 is `PIN_COMMAND_PIN_KEY`, not a row of this table.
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

/// Command index for a `Space` press that also matched the pin-key chord (13).
///
/// Not a row of `PIN_KEY_COMMANDS`: `Space` is both the pin key and a media pin's play/pause.
/// GOTCHA: `src/shell/key_input.rs::key_hook_proc` replaces `PIN_COMMAND_TOGGLE_PLAYBACK` (3)
/// with this index when the key is `Space` and `pin_chord_matches(vk, main_slots)`, so the loop
/// answers `PinCommand::PinKey` (see
/// `src/ui/preview_window/window_proc.rs::hook_pin_key_command`).
pub(crate) const PIN_COMMAND_PIN_KEY: u8 = 13;

/// Number of `PIN_KEY_PRESSES` counters per block: one per `PIN_KEY_COMMANDS` row plus the
/// `PIN_COMMAND_PIN_KEY` slot. INVARIANT: every `PIN_KEY_COMMANDS` index is `< PIN_COMMAND_COUNT`
/// (asserted by `src/shell/key_input.rs` tests).
pub(crate) const PIN_COMMAND_COUNT: usize = 14;

/// Number of Win-chord counters per block (`PIN_WIN_CHORDS`): 0 minimize, 1/2 move to the display
/// left/right — same order as `src/shell/key_input.rs::PinWinChord::counted` and
/// `src/ui/preview_window/window_proc.rs::hook_pin_win_chord`.
pub(crate) const PIN_WIN_CHORD_COUNT: usize = 3;

/// Command index of `PIN_KEY_COMMANDS` for virtual key `vk`, or `None` if no pin key.
/// Caller: `src/shell/key_input.rs::key_hook_proc`.
pub(crate) fn pin_key_command(vk: i32) -> Option<u8> {
    PIN_KEY_COMMANDS
        .iter()
        .find(|(key, _)| *key == vk)
        .map(|(_, command)| *command)
}

/// Whether `message` is one a pinned window acts on: only `WM_KEYDOWN` (never `WM_SYSKEYDOWN`,
/// `WM_KEYUP` or `WM_SYSKEYUP`).
///
/// GOTCHA: a pinned window handles `WM_KEYDOWN | WM_SYSKEYDOWN` but answers only a plain
/// keydown; system chords are swallowed (`Alt+F4` cannot close it, `Alt+Tab` cannot leave it).
/// The hook must use the same rule or it counts a chord the window threw away for a caret this
/// app is in. XREF: `src/ui/preview_window/window_proc.rs::pinned_key_message_command`.
pub(crate) fn pin_key_message_acts(message: u32) -> bool {
    message == windows::Win32::UI::WindowsAndMessaging::WM_KEYDOWN
}

/// Whether `window` is a window of a viewer process this run started (hover, pin, film host,
/// bubble/menu, taskbar stand-in, engine host — any window that viewer made).
///
/// CONTRACT: answer is purely by process: `GetWindowThreadProcessId(window)` matches
/// `the_viewer_process()` (the tray-started viewer, or current pid when `THE_VIEWER` is `0`) or
/// an entry of `DETACHED_VIEWER_PIDS` (a viewer whose pin became a window of its own). `window ==
/// 0` or pid `0` answers false. WHY process, not a window list: the preview side makes windows as
/// needed, so a published list would leak on every new window.
/// Called on the Explorer hook's press path so a press on one of our windows counts as a listing
/// click (`src/shell/explorer_hook/window_state.rs::click_is_over_a_listing`).
pub(crate) fn window_is_a_viewers(window: isize) -> bool {
    if window == 0 {
        return false;
    }

    let mut pid = 0u32;
    // SAFETY: GetWindowThreadProcessId only reads the window's process id into the caller's pid.
    unsafe {
        GetWindowThreadProcessId(HWND(window as *mut core::ffi::c_void), Some(&mut pid));
    }

    pid != 0 && (pid == the_viewer_process() || is_a_window_of_its_own(pid))
}

/// Pid of the viewer process the tray started, or `0` when previews run in this process (fallback
/// run, tests). `the_viewer_process()` resolves `0` to `GetCurrentProcessId`.
///
/// Written in `src/app/viewer.rs` when a viewer is begun (its pid) or cleared (`0`); read on the
/// hook press path, so one atomic and no lock.
static THE_VIEWER: AtomicU32 = AtomicU32::new(0);

/// Publish the viewer process pid (`0` = this process); see `THE_VIEWER`.
pub(crate) fn note_the_viewer_process(pid: u32) {
    THE_VIEWER.store(pid, Ordering::Release);
}

/// Ring capacity for detached-viewer pids (`DETACHED_VIEWER_PIDS`): `DETACHED_VIEWERS` fixed
/// slots, lock-free for the hook press path (`THE_VIEWER` is an atomic for the same reason).
///
/// GOTCHA: a run that detaches more than this overwrites the oldest pid, so a press on that
/// window is misread as not-ours; grow the ring if a user ever hits it.
const DETACHED_VIEWERS: usize = 16;

/// Detached-viewer pids: every viewer whose pin became a window of its own and which draws only
/// that window from then on (see `src/app/viewer.rs::another_viewer_is_owed`,
/// `src/app/detach.rs`). Fixed ring of `DETACHED_VIEWERS`; read with `Acquire`.
static DETACHED_VIEWER_PIDS: [AtomicU32; DETACHED_VIEWERS] =
    [const { AtomicU32::new(0) }; DETACHED_VIEWERS];

/// Cursor for `DETACHED_VIEWER_PIDS`: slot = `fetch_add(1, Relaxed) % DETACHED_VIEWERS`, reused
/// when the ring wraps; each slot is published with `Release`.
static NEXT_DETACHED_VIEWER: AtomicUsize = AtomicUsize::new(0);

/// Record `pid` in the next `DETACHED_VIEWER_PIDS` slot; `pid == 0` is ignored.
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

/// Whether the recorded serving viewer (`THE_VIEWER`) is in `DETACHED_VIEWER_PIDS`, i.e. its pin
/// became a window of its own and a replacement viewer is owed (`THE_VIEWER == 0` -> false).
/// XREF: `src/app/viewer.rs::make_sure_a_viewer_is_standing`, `another_viewer_is_owed`.
pub(crate) fn the_viewer_has_left() -> bool {
    let noted = THE_VIEWER.load(Ordering::Acquire);
    noted != 0 && is_a_window_of_its_own(noted)
}

/// Whether `pid` is in the detached-viewer ring (`DETACHED_VIEWER_PIDS`).
fn is_a_window_of_its_own(pid: u32) -> bool {
    DETACHED_VIEWER_PIDS
        .iter()
        .any(|slot| slot.load(Ordering::Acquire) == pid)
}

/// Current live-config publication generation in the run facts: starts `0`, wraps; bumped by
/// `bump_config_generation` so readers (`src/shell/explorer_hook/hook_session.rs::CachedHookConfig`)
/// detect publishes across processes.
pub(crate) fn config_generation() -> u64 {
    the_run_facts().config_generation.load(Ordering::Acquire)
}

/// Increment `config_generation` (`AcqRel`) and return the new value; called under the `CONFIG`
/// lock by `src/config/mod.rs::commit_config` and by the tray config watcher on manual edits.
pub(crate) fn bump_config_generation() -> u64 {
    the_run_facts()
        .config_generation
        .fetch_add(1, Ordering::AcqRel)
        .wrapping_add(1)
}

/// Ask every viewer (serving + detached) to shut down gracefully and wake their loops.
///
/// ORDER: set `shutdown_requested` in the run facts; signal the run `preview_channel_event`
/// (`wake_preview_loop`), `config_changed_event` plus each standing block's viewer wake
/// (`wake_config_watcher`), then the run-named `preview_shutdown_event` that viewer main threads
/// wait on in `wait_for_the_viewer_exit`. Preview loops poll `shutdown_requested()`.
pub(crate) fn request_shutdown() {
    the_run_facts()
        .shutdown_requested
        .store(true, Ordering::Release);
    wake_preview_loop();
    wake_config_watcher();
    // SAFETY: run-owned event handle (null if creation failed; SetEvent then fails harmlessly),
    // no pointer is dereferenced.
    unsafe {
        let _ = SetEvent(preview_shutdown_event());
    }
}

/// Whether the tray has requested graceful shutdown (shared flag set by `request_shutdown`).
pub(crate) fn shutdown_requested() -> bool {
    the_run_facts().shutdown_requested.load(Ordering::Acquire)
}

/// Whether any run block is owned by a live process other than `exclude_pid`
/// (`src/app/engine_processes.rs::is_running`); bounds the shutdown wait in `main`.
pub(crate) fn any_live_viewer_other_than(exclude_pid: u32) -> bool {
    the_run_facts()
        .has_live_viewer_excluding(&[exclude_pid], crate::app::engine_processes::is_running)
}

/// Whether any detached viewer is alive: a live pid in `DETACHED_VIEWER_PIDS`, or a live block
/// owner outside this tray pid and `THE_VIEWER` (`has_live_viewer_excluding`; `is_alive` is
/// injected for tests). Caller: `src/app/updates.rs::the_app_is_idle_with`.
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

/// Pid used as the serving viewer for block lookups and window checks: `THE_VIEWER` if nonzero,
/// else `GetCurrentProcessId` (`0` means this process).
fn the_viewer_process() -> u32 {
    let noted = THE_VIEWER.load(Ordering::Acquire);
    if noted != 0 {
        return noted;
    }

    // SAFETY: GetCurrentProcessId has no preconditions and dereferences nothing.
    unsafe { GetCurrentProcessId() }
}

// Seam re-exports: tray-side items the preview side consumes (`view_sort_of`, `SortKey`,
// `ViewSort`, `FONT_SIZE_CHOICES`) and preview-side entry points the tray side calls. Callers
// stay on `crate::app::seam::*`, so a body can later become a message or fact without touching
// call sites.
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

/// Serializes tests that mutate process-wide run-input facts (`PIN_PRESS_SEQ`,
/// `PIN_PRESS_ANSWERED_SEQ`, click/run-input counters in `LOCAL_FACTS`; see `the_input_facts`).
#[cfg(test)]
pub(crate) static THE_INPUT_FACTS: Mutex<()> = Mutex::new(());

/// Serializes seam tests that create/open the process-named section (`a_section_of_this_run`),
/// touch `PREVIEW_SENDER` or reset shared run facts. `the_seam_name` includes this pid, so there
/// is one section per test binary.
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

    /// Lock guard for `THE_INPUT_FACTS`, poison recovered: tests that mutate input facts take turns.
    fn the_input_facts() -> std::sync::MutexGuard<'static, ()> {
        THE_INPUT_FACTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    /// Env var marking a child test process: its value is the tray/test pid the child joins. Used
    /// by the multi-process seam tests (see `a_run_keeps_beginning_viewers_past_the_blocks_it_has`,
    /// `a_viewer_of_another_process_draws_from_the_section_the_tray_opened`,
    /// `two_viewers_stand_in_blocks_of_their_own`).
    const THE_SECOND_PROCESS: &str = "RHP_SEAM_SECOND_PROCESS";

    /// Env var picking which of the two viewers a child of `two_viewers_stand_in_blocks_of_their_own`
    /// is (`1` or `2`): each publishes values only its own block should hold.
    const WHICH_VIEWER: &str = "RHP_SEAM_BLOCK";

    /// Upper bound for a wait on the other process; also the bound on `tray_channel_event`.
    const AN_ANSWER: Duration = Duration::from_secs(5);

    /// Bound for the child process's own waits (ms): a wake that never comes sits this out — the
    /// worst a broken seam can cost this test.
    const A_WAKE: u32 = 2000;

    /// Delay before the first process signals so the child's wait is already armed; a wake answered
    /// before the wait exists would prove the ring, not the wake. Kept short: long blocks here tip
    /// the suite's flaky window tests over.
    const AN_ARMED_WAIT: Duration = Duration::from_millis(30);

    /// Poll interval (ms) for fact/ring waits, used by both processes.
    const A_LOOK: Duration = Duration::from_millis(1);

    /// Sample carried `PreviewMessage`s exercising each field shape, including the unit variant
    /// `PreviewMessage::PinWalkAgain` (`PIN_WALK_AGAIN`, carried by `SeamMessage::of_preview`).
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
            PreviewMessage::PinWalkAgain,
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

    /// Both captured streams of a child test process (stdout + stderr, lossy UTF-8) for assertion
    /// output; panic output may be on either.
    fn what_it_said(ended: &std::process::Output) -> String {
        format!(
            "{}{}",
            String::from_utf8_lossy(&ended.stdout),
            String::from_utf8_lossy(&ended.stderr)
        )
    }

    /// Round-trip a message through a slot: `of_preview` -> `as_preview` -> `of_preview` must return
    /// the identical slot; any field a conversion drops fails here.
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

    /// **A block with no `PIN_UP` never shadows the standing pin's box, buttons or windows.**
    /// CONTRACT: `the_pin_block` (`PIN_UP` set) is preferred by `preview_window_rect`,
    /// `pin_button_covers`, `the_bubble_window` and `the_menu_window`; a dead viewer's stale box and
    /// button boxes are ignored while a live pin stands (they once refused clicks after a detached
    /// window closed).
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

    /// **A crashed viewer's pin block no longer holds the pin gate or answers presses.**
    /// A viewer that dies with a pin standing leaves its block claimed with `pin_up`, last box,
    /// buttons, windows, key owner and hover facts set (nothing ran to withdraw them). Read as live,
    /// that pin would block every hover and pin press for the rest of the session.
    /// CONTRACT: `owner_is_alive` fails for the dead pid; `asked_blocks`/`the_pin_block` skip it;
    /// `the_serving_facts` falls back to this live block at rest; `a_block_can_be_had` reports the
    /// dead block reclaimable by a replacement viewer.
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

    /// Restores `THE_VIEWER` via `note_the_viewer_process` on drop, for tests that set it.
    struct ViewerPutBack(u32);

    impl Drop for ViewerPutBack {
        fn drop(&mut self) {
            note_the_viewer_process(self.0);
        }
    }

    /// **Releasing a viewer's block leaves nothing of its pin behind.**
    /// `release_this_block` runs `ViewerFacts::reset` then stores owner `0`: boxes return to
    /// `NO_REGION`, handles/key flags to `0`/false, so the next viewer to claim the block reads no
    /// stale pin.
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

    /// **The wheel gate tracks published wheel regions and a released block clears its bit.**
    /// `PublishedRegion::publish` on a wheel region sets/clears the block's bit in
    /// `wheel_region_blocks`; `release_this_block`/`reset` clears it, so a viewer exiting cannot
    /// leave the one-load gate stuck on.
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

        // Other tests can leave wheel regions published; clear all wheel regions first to assert the off state.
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

    /// **Pin facts come only from the block whose `PIN_UP` is set, and a name is published whole or
    /// not at all.**
    /// INVARIANT: `pinned_path` and `pin_is_on_its_way_to` ask only `the_pin_block`; a block with no
    /// pin up (a viewer that left the ring mid-load) cannot publish the pin's path or in-flight file.
    /// A path longer than `SEAM_PIN_PATH_UNITS` is published as no path.
    /// Tests use `LOCAL_FACTS` (shared for the binary), so fields are restored at the end.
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

        // A name longer than the facts can hold is published as no name, not half of one.
        let long = PathBuf::from("a".repeat(SEAM_PIN_PATH_UNITS + 1));
        publish_the_pinned_path(Some(long.as_path()));
        assert_eq!(pinned_path(), None);

        // **A window that left the ring mid-load**: a block standing on its own with a file in flight
        // and no pin up. `pin_is_on_its_way_to` must answer false so picks of that file are not dropped.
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

    /// **A `PinnedPathReader` reuses its decoded name until the block or `pin_path_writing` moves.**
    /// The Explorer hook refreshes it on pinned ticks while `Update Preview` is on; without the
    /// `(block, writing)` check every ask rebuilt the `PathBuf` and re-decoded the UTF-16 buffer.
    /// CONTRACT: a buffer change without a write-count bump stays cached; a real publish (including
    /// an empty path) is read; `None` block clears the cache.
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

    /// **`take_the_pointer_file` consumes the file under the pointer.**
    /// CONTRACT: `publish_the_pointer_file(Some(path))` then first take yields `Some(path)`; a second
    /// take yields `None`, so an answered press cannot be answered again.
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

    /// `ask_the_pin_to_go_behind_in` writes the window handle into `PIN_BEHIND_ASK` of every
    /// standing block; `take_the_pin_behind_ask` swaps the serving block's value to 0 and returns
    /// it once.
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

        // Restore `THE_VIEWER = 0`: this process's own previews, the state every other test reads.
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

        // Map the section in-process without publishing it (`MAPPED_FACTS` stays null), so other
        // tests' `LOCAL_FACTS` are untouched; `_the_section_is_mine` guards the named section.
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section every run can open");
        };
        // SAFETY: view of this run's own section just written with `SeamFacts::new()` and told to
        // nobody; `_the_section_is_mine` excludes other seam tests.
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

        // The ring is the one part of the section nothing else in this test touches; push/pop runs
        // on the mapped bytes.
        assert!(facts
            .preview_ring
            .push(SeamMessage::of(SeamMessage::HIDE, &[7]), "test"));
        assert_eq!(
            facts.preview_ring.pop().map(|message| message.numbers[0]),
            Some(7)
        );
    }

    /// **`PreviewMessage::PinAnswered` has a road a fixed slot does not.**
    /// `PinPlanned` carries a `PinStep` (`order: Vec<PathBuf>`) or an `OpenWith` name, so
    /// `SeamMessage::of_preview` returns `None`; `send_preview` falls back to this process's own
    /// channel (`send_preview_here`), read beside the ring by `next_preview_message`. Offered only to
    /// the ring, every Next/Previous press would time out `PIN_JOB_GIVEUP`
    /// (`src/ui/preview_window/pin_walk.rs::PIN_JOB_GIVEUP`) and the pin would never show the file
    /// it stepped onto.
    #[test]
    fn the_pin_planners_answer_has_a_road_a_slot_does_not() {
        // `send_preview_here` sends via process-local `PREVIEW_SENDER` and calls `wake_preview_loop`;
        // `_the_section_is_mine` serializes the seam tests that also install a sender or use the
        // section (see `the_one_section`).
        let _the_section_is_mine = the_one_section();

        let answer = PreviewMessage::PinAnswered(PinPlanned::OpenWith {
            path: PathBuf::from("listing/a note.txt"),
            name: "Notepad".to_string(),
        });

        // A slot cannot carry it: `SeamMessage::of_preview` returns `None`.
        assert!(
            SeamMessage::of_preview(&answer).is_none(),
            "the pin's answer is not a slot's to carry"
        );

        // The process channel carries it: `send_preview_here` -> `PREVIEW_SENDER` -> `rx`.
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

    /// **A press the tray's hook answers is heard by the process holding the pin.**
    /// `pinned()` (`src/ui/preview_window/requests.rs::pinned` ->
    /// `src/ui/preview_window/pin_window.rs::pin_is_up_here`) is process-local and false in the tray
    /// when the viewer holds the pin. Asked of that alone, `press_pinned_preview` and
    /// `pin_press_was_not_a_pick` returned early and the viewer heard nothing (no press to re-raise,
    /// no put-back behind the listing). They check
    /// `src/ui/preview_window/requests.rs::a_pin_is_up_anywhere` =
    /// `pinned() || seam::the_pin_is_up`.
    #[test]
    fn a_press_in_the_listing_reaches_a_pin_the_other_process_is_holding() {
        // Installs a test channel in `PREVIEW_SENDER` and sets the seam `PIN_UP` fact;
        // `_the_section_is_mine` serializes the seam tests that do the same.
        let _the_section_is_mine = the_one_section();

        let (tx, rx) = std::sync::mpsc::channel();
        let previous = PREVIEW_SENDER
            .lock()
            .ok()
            .and_then(|mut held| held.replace(tx));

        // Only the published seam fact is set (`PIN_UP`), not the local `PIN_UP_HERE` behind
        // `pinned()`: the tray's state when the viewer holds the pin.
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

    /// CONTRACT: `claim_a_block` hands out free slots in index order (`facts_of(pid)` maps pid to
    /// block); when every owner is live it returns `None` and `a_block_can_be_had` is false.
    #[test]
    fn every_block_a_run_has_is_claimed_once_and_the_last_one_is_none() {
        let _the_section_is_mine = the_one_section();
        let Some(facts) = a_section_of_this_run() else {
            panic!("a section every run can open");
        };
        // SAFETY: view of this run's own section (`a_section_of_this_run`); its blocks are this
        // test's to claim/reset while `_the_section_is_mine` is held.
        let facts = unsafe { &*facts };
        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
        }

        // One block per viewer in free-slot order; `facts_of(pid)` finds a block by owner pid.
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

        // Claimed pids 1..=SEAM_VIEWERS may be real processes on the machine, so make every owner
        // this test's own live pid: a full pool whose owners are alive answers `None` to
        // `claim_a_block` and false to `a_block_can_be_had` (what a detach checks first).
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

    /// **A dead viewer's block is reclaimed by the next viewer.**
    /// A clean exit releases its block (`release_this_block` clears owner), but a crash (or any
    /// exit that skips release) leaves the block claimed by a gone pid. Without the dead-owner pass
    /// in `claim_a_block` (`is_alive(gone)` false -> reset and reuse) a run would spend its blocks
    /// and later viewers would stop at start-up ("every block of the run's facts is stood in; this
    /// viewer stops", see `join_the_seam_section`).
    ///
    /// The child runs only this test: it joins via `join_the_seam_section`, claims a block and exits
    /// without releasing, leaving a block owned by a gone pid. Every other block is then stamped
    /// with that pid, as if all its viewers had died, and new viewers are begun to prove the
    /// dead-owner pass keeps reusing blocks.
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
        // SAFETY: view of this run's own section (`a_section_of_this_run`); its blocks are this
        // test's to mark while `_the_section_is_mine` is held.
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

        // Stamp every other block with the gone viewer's pid: a run whose windows all closed.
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

        // And a third: a run keeps beginning viewers against its block count, not against how many
        // viewers it has begun.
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

    /// Spawn this test binary as a child viewer of the run (runs
    /// `a_run_keeps_beginning_viewers_past_the_blocks_it_has` with `THE_SECOND_PROCESS` set): it
    /// joins, claims a block, prints `block <index>` and exits without releasing. Returns
    /// `(block_index, child_pid)`.
    fn a_viewer_stops_after_its_block() -> (usize, u32) {
        let child = crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        .arg(stringify!(
            a_run_keeps_beginning_viewers_past_the_blocks_it_has
        ))
        // The block index is printed on the child's stdout (piped; `--nocapture` stops libtest
        // buffering it) and parsed after the child exits.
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

    /// Child half: `join_the_seam_section(tray)`, print `joined 1 block <index>`, return immediately
    /// so the block keeps a gone owner (see `claim_a_block`).
    fn a_viewer_that_stops_once_it_has_a_block(tray: u32) {
        let joined = join_the_seam_section(tray);
        assert!(joined, "the section the tray opened is joined");
        let at = the_block_it_stands_in().unwrap_or(NO_BLOCK);
        println!("joined 1 block {at}");
    }

    /// Index in `the_run_facts().viewers` of the block `the_facts()` resolves to (`THE_OWN_BLOCK`
    /// when claimed, else index 0 from the `the_facts` fallback).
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

    /// **Seam over a real process boundary — the only multi-process test here.**
    /// Other tests read `LOCAL_FACTS` or an in-process section; the shared section, the named events
    /// (`preview_channel_event`, `tray_channel_event`, `config_changed_event`) and the message rings
    /// are otherwise never exercised across processes. The child is this same test binary running
    /// this test with `THE_SECOND_PROCESS` set, joining through `join_the_seam_section`.
    ///
    /// Proves both directions: a tray-published fact is read by the viewer; a tray-pushed
    /// `PreviewMessage::Show` is popped by the viewer with path/point/region whole; the
    /// tray-signalled preview event wakes an already-armed wait in the viewer; a viewer-published
    /// fact and `TrayMessage::PinClick` on `tray_ring` are read by the tray and signal its event.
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

        // ORDER: create the section and both message events before spawning the child. A named event
        // lives only while some handle exists; a child that created or signalled one and exited first
        // would leave this side creating a fresh unsignalled object and waiting out the bound (see
        // `preview_channel_event`, `tray_channel_event`).
        let _ = preview_channel_event();
        let _ = tray_channel_event();

        // SAFETY: `a_section_of_this_run` mapped a whole `SeamFacts` (written at rest) and keeps the
        // handle for process life; `_the_section_is_mine` excludes other seam tests.
        let facts = unsafe { &*facts };

        let child = crate::app::engine_processes::hidden_command(
            std::env::current_exe().expect("this test's own binary"),
        )
        // Run this same test by name with `THE_SECOND_PROCESS` set: the test detects it and becomes
        // the child viewer (see above).
        .arg(stringify!(
            a_viewer_of_another_process_draws_from_the_section_the_tray_opened
        ))
        .env(THE_SECOND_PROCESS, std::process::id().to_string())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("a second process of this test binary");

        // The child signals readiness by publishing `preview_under_pointer` (first fact after
        // joining), not by making an event; the parent polls `facts_of(child_pid)` for its block,
        // then the fact.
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

        // Tray -> viewer: write a fact into the child's block, push a `Show` onto the preview ring,
        // wait so the child's wait is armed, then signal the run preview event (as `send_preview` does).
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
        // SAFETY: run-owned event; SetEvent only signals it (same wake `send_preview` sends), no
        // pointer is dereferenced.
        unsafe {
            let _ = SetEvent(preview_channel_event());
        }

        // SAFETY: run-owned event waited on with a bound; no pointer is dereferenced.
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

    /// **A detached window is woken on its own pid-named event, not the run's preview event.**
    /// The run preview event belongs to the serving viewer; a detached window waiting on it would
    /// reset a wake meant for the hovers (see `wait_preview_channel`). Its own event
    /// (`this_viewers_wake_event`) is also what `wake_the_viewer_of` opens by owner pid.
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
        // SAFETY: this process's own event, reset; no pointer is dereferenced.
        unsafe {
            let _ = ResetEvent(wake);
        }

        let _detached = DetachedNoLonger;
        crate::app::detach::this_window_is_its_own();
        wake_preview_loop();

        // SAFETY: this process's own event, polled with zero timeout; no pointer is dereferenced.
        assert_eq!(
            unsafe { WaitForSingleObject(wake, 0) },
            WAIT_OBJECT_0,
            "the wake a detached window is sent lands on its own event"
        );
    }

    /// Child half: join, assert this pid's own block, publish readiness, wait on the tray's preview
    /// event, verify the hover taken from the ring and the published fact, then publish a fact and a
    /// `PinClick` notice back to the tray and signal its event.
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
        // Ready fact: the one thing both processes read without an event (see the wait above);
        // nothing here waits on the tray's signal before this is stored.
        facts.preview_under_pointer.store(1, Ordering::Release);

        // SAFETY: run event (named for the tray pid) waited on with `A_WAKE` bound; no pointer is
        // dereferenced.
        assert_eq!(
            unsafe { WaitForSingleObject(preview_channel_event(), A_WAKE) },
            WAIT_OBJECT_0,
            "the wait the tray's wake had to reach ends on that signal rather than on the bound"
        );

        // GOTCHA: the preview event is named for the tray pid and shared with every other test in the
        // parent binary that sends a preview, so the wait proves a signal reached, not that it was the
        // tray's. Poll `preview_ring` until the expected hover appears (bounded by `AN_ANSWER`).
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

        // Viewer -> tray: publish a fact the tray reads, push a `PinClick` notice on `tray_ring`, and
        // signal `tray_channel_event`.
        facts.text_scroll_delta.store(-3, Ordering::Release);
        assert!(
            run.tray_ring.push(
                SeamMessage::of_tray(&TrayMessage::PinClick("the second process".to_owned()))
                    .expect("a notice that fits a slot"),
                "test"
            ),
            "the tray ring has room for one notice"
        );
        // SAFETY: run-owned event; SetEvent only signals it, no pointer dereference.
        unsafe {
            let _ = SetEvent(tray_channel_event());
        }
    }

    /// **Two viewers stand at once and neither one's facts are the other's.**
    /// A run has two viewers after a pin detaches: the serving viewer and the window that left the
    /// ring and kept its block. Before per-viewer blocks both wrote one record (notch boxes, pointer,
    /// pin handles = last writer). This test spawns two viewers of this binary; each claims a block
    /// and publishes only its own values; the tray reads each by pid (`facts_of`) and writes run-wide
    /// requests into every standing block (`blocks`).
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
        // SAFETY: view of this run's own section (`a_section_of_this_run`); its blocks are this
        // test's to claim while `_the_section_is_mine` is held.
        let facts = unsafe { &*facts };

        // The process-named section persists across tests: reset only fields this test reads
        // (`owner`, `pin_zoom_delta`, `pin_bubble_hwnd`, `preview_under_pointer`, `pin_presses`,
        // `pin_end_requested`); others keep whatever the prior test left.
        for block in facts.viewers.iter() {
            block.owner.store(0, Ordering::Release);
            block.pin_zoom_delta.store(0, Ordering::Release);
            block.pin_bubble_hwnd.store(0, Ordering::Release);
            block.preview_under_pointer.store(0, Ordering::Release);
            block.pin_presses.store(0, Ordering::Release);
            block.pin_end_requested.store(false, Ordering::Release);
        }

        // Tray claims its own block first (as `open_the_seam_section` does), so the two children get
        // blocks 1 and 2 rather than sharing the tray's block 0.
        assert!(
            facts.claim_a_block(std::process::id()).is_some(),
            "a block for the run itself"
        );

        let first = a_viewer_of_block(1);
        let second = a_viewer_of_block(2);

        // Ready signal: each child writes non-default values into its own block; the tray waits for
        // `facts_of(child_pid)` to show `pin_zoom_delta != 0`, written only by that block's owner.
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

        // INVARIANT: no crosstalk — each block holds only the values its own viewer published.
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

        // Per-block hover admission: `the_pointer_is_on(block)` reads `PREVIEW_UNDER_POINTER` of that
        // block; the wheel asks it of the block whose box the notch was turned in
        // (`src/shell/wheel_input.rs::preview_takes_the_wheel`).
        assert!(
            the_pointer_is_on(one),
            "the pointer stands on the serving viewer's preview"
        );
        assert!(
            !the_pointer_is_on(two),
            "and on nothing the window that left the ring drew"
        );

        // Run-wide writes fan out to every standing block (`count_a_pin_press_in`,
        // `ask_the_pin_to_come_down_in`): each viewer's block must see the press count and end ask.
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

    /// Spawn this test binary as viewer `which` (`1` or `2`) of the current tray pid: sets
    /// `THE_SECOND_PROCESS` and `WHICH_VIEWER`, pipes stdout/stderr.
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

    /// Child half: join, assert this pid owns its block, publish `pin_zoom_delta = -7*which`,
    /// `pin_bubble_hwnd = 0x1000*which`, `preview_under_pointer = (which == 1)`, then wait for the
    /// tray's `pin_end_requested` and assert `pin_presses == 1`.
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
        // Viewer 1 models the serving viewer (`preview_under_pointer = 1` so `the_pointer_is_on` is
        // true); viewer 2 the window that left the ring (`0`).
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

    /// CONTRACT: `claim_a_block_with` with an all-dead liveness probe reclaims the first dead slot
    /// (index 0 here), runs `ViewerFacts::reset` (boxes/counters/flags at rest) and only then
    /// publishes the new owner pid.
    #[test]
    fn reclaiming_dead_viewer_slot_zeroes_all_stale_fields() {
        let seam = SeamFacts::new();
        // Fill every slot with a non-zero owner pid (probe below reports all dead) and dirty fields.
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

        // Reclaim slot 0 for new pid 99_999 (probe says every previous pid is dead).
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

    /// CONTRACT: with a writer alternating two pin paths under concurrent readers, every `Some` read
    /// is one of the two (no torn path) and the success rate clears the test's threshold.
    #[test]
    fn seqlock_readers_retry_under_concurrent_writes() {
        use std::sync::Arc;

        let facts = Arc::new(ViewerFacts::new());
        let done = Arc::new(AtomicBool::new(false));
        let path_a = PathBuf::from(r"C:\folder\alpha_file_name.png");
        let path_b = PathBuf::from(r"C:\folder\beta_longer_file_name.mkv");
        write_pin_path_into(&facts, &path_a);

        // Concurrent write stress: writer alternates two paths; readers must never see a torn value.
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

    /// Test writer for the pin-path seqlock: bump `pin_path_writing` odd, store UTF-16 units and
    /// `pin_path_len`, bump even (`Release`) — the protocol of `publish_the_pinned_path`.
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

    /// CONTRACT: `SeamFacts::new` starts `shutdown_requested == false` and `config_generation == 0`;
    /// `has_live_viewer_excluding` is true only for an owner other than `0`/`CLAIMING_OWNER`,
    /// outside the excluded set, that `is_alive` accepts.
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

        // Detached viewer 30 is alive -> has_live_viewer_excluding true (blocks idle).
        assert!(seam.has_live_viewer_excluding(&[10, 20], |pid| pid == 30));
        // All owners excluded or gone -> false (idle allowed).
        assert!(!seam.has_live_viewer_excluding(&[10, 20], |_| false));
    }

    /// CONTRACT: `publish_preview_cursor_hover` packs flags into bits 0..=5 (`image`, `video`,
    /// `engine`, `custom`, `custom_active`, `custom_settling`); `cursor_preview_hover` unpacks;
    /// `PreviewCursorHover::any()` covers image|video|engine|custom only, so `custom_active` /
    /// `custom_settling` alone do not count as over a preview.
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

    /// **A press is numbered before it is counted, and its answer has its own number.**
    /// `note_a_pin_press_at` bumps `PIN_PRESS_SEQ` then counts into every standing block; a cold
    /// press drained before the Explorer hook has answered (`pin_press_answered_seq() < seq`) is
    /// requeued via `requeue_presses` instead of being spent on an empty pointer file, and the hook
    /// notes the seq its answer covered (`note_pin_press_answered`).
    /// Tests share `LOCAL_FACTS`, so values are compared against prior snapshots (another test may
    /// count a press beside it).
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

        // `PIN_PRESSES` lives in the serving block; `requeue_presses(2)` adds back to that block.
        let block = the_serving_facts();
        let held = PIN_PRESSES.in_block(block).load(Ordering::Acquire);
        requeue_presses(2);
        assert!(
            PIN_PRESSES.in_block(block).load(Ordering::Acquire) >= held + 2,
            "the drained press is back on the count it was taken from"
        );
        let _ = take_presses();
    }

    /// **A counted press carries its press-time snapshot before its number goes up.**
    /// `note_a_pin_press_at` writes `keyboard_last`, `explorer_fg`, `point`, `wheel_tick` and sets
    /// `has_snapshot` before bumping `PIN_PRESS_SEQ`, so a reader that sees the new seq reads that
    /// press's snapshot. Fresh facts: `has_snapshot == false`, zero fields (see
    /// `pin_press_snapshot`).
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

    /// **A click's point and side are published before `click_ticket` is bumped.**
    /// A reader that sees the new ticket sees the click it belongs to; fresh facts hold zeros / false
    /// (see `note_a_click`).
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
