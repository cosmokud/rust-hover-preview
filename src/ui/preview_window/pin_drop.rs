//! Files dropped on a pinned window: read on the UI thread, one showable file per drop.
//!
//! CONTRACT: the real pin window (`src/ui/preview_window/pin_real_window.rs::real_pin_window_at`)
//! and the collapsed bubble (`src/ui/preview_window/pin_bubble.rs::pin_bubble_window`) call
//! `DragAcceptFiles` through `take_files_dropped_on`. Each window's procedure answers
//! `WM_DROPFILES` itself: the shared window procedure (`src/ui/preview_window/window_proc.rs`)
//! serves `PREVIEW_CLASS`/`REAL_PIN_CLASS` and answers only while `pinned()`; `pin_bubble_proc`
//! serves `PIN_BUBBLE_CLASS` (the collapsed pin's window, shown while the pin's own window is
//! hidden) and answers unconditionally, writing `put_away` from `pin_is_collapsed()` and waking the
//! loop.
//! ORDER: both procedures call `take_drop` on `WM_DROPFILES`: reads entry 0, calls
//! `DragFinish` on every road, filters with `the_pin_can_show`, stores `DroppedOn` in
//! `PIN_DROP`, wakes the preview loop (`crate::app::seam::wake_preview_loop`). The loop's tick
//! drains `take_dropped_on` at the top of the pick arm into the same `pin_pick` slot a listing
//! pick uses, then plans with `pin_update_plan` and installs by the ordinary pick road
//! (`src/ui/preview_window/event_loop.rs::run_preview_window`).
//! INVARIANT: a drop clears `pin_walk`; the next walk press re-anchors on the dropped file and
//! `pin_navigation::list_for` reads the dropped file's folder, not the pin's origin folder.
//! WHY: a drop is user-named (`pin_walk::take_pin_pick` returns `user_named` true), so it
//! bypasses the `Pin Mode -> Update Preview` gate that governs listing picks behind a pin
//! (`pin_pick_dropped || pin_update_enabled() || !user_named` in
//! `src/ui/preview_window/event_loop.rs`).
//! CONTRACT: an unshowable drop does nothing and shows nothing (no pick, load, walk or paint;
//! the current file stays); only opt-in `RHP_PIN_TRACE` logs it (`pin_trace::asked`).
//! The filter runs at arrival in `take_drop`, not where a pick is refused, because a pick
//! refusal steps the walk over the file (`pin_step_off`) and a drop is not a walk step.
//! GOTCHA: showability is asked of the name, not the content, because this runs on the UI
//! thread that draws and pumps the pin window (`the_pin_can_show`).

use super::pin_trace::note_pin_trace;
use super::*;
use std::ffi::OsString;
use std::os::windows::ffi::OsStringExt;

/// Slot for the one file a drop names, drained by the preview loop's tick.
///
/// WHY a slot: the window procedure answers `WM_DROPFILES` and returns before the loop's next
/// tick plans a pick; the `HDROP` is consumed at arrival and only the path crosses.
/// XREF: written in `src/ui/preview_window/window_proc.rs` and
/// `src/ui/preview_window/pin_bubble.rs` `WM_DROPFILES`; drained in
/// `src/ui/preview_window/event_loop.rs` beside `pin_pick`.
pub(super) static PIN_DROP: Lazy<Mutex<Option<DroppedOn>>> = Lazy::new(|| Mutex::new(None));

/// A dropped file and whether it landed on a put-away (collapsed) pin.
///
/// CONTRACT: a drop is user-named, so the pick arm installs it regardless of the
/// `Pin Mode -> Update Preview` gate (`pin_pick_dropped` in
/// `src/ui/preview_window/event_loop.rs`).
pub(super) struct DroppedOn {
    pub(super) path: PathBuf,
    /// True when the pin was collapsed (bubble) at drop time (`pin_is_collapsed()` at arrival in
    /// either `WM_DROPFILES` proc): the loop restores it with
    /// `restore_pin(&Win32PinWindow, PinRestore::Update)` before installing the file
    /// (`src/ui/preview_window/event_loop.rs`; see
    /// `src/ui/preview_window/pin_bubble.rs::restore_pin`).
    pub(super) put_away: bool,
}

/// Take the file a drop left for the loop, if any.
pub(super) fn take_dropped_on() -> Option<DroppedOn> {
    PIN_DROP.lock().ok().and_then(|mut slot| slot.take())
}

/// Read one drop: its file if the pin can show it, else `None`.
///
/// ORDER: reads entry 0 (`read_dropped_file`), then calls `DragFinish(drop)` on every road
/// (accepted, refused, empty) before returning; `DragFinish` is the Shell's answer for the
/// list and must run before the window procedure returns.
/// CONTRACT: unshowable path -> `None`; the refusal is traced only when `pin_trace::asked()`.
/// SAFETY: `drop` is the `WM_DROPFILES` `HDROP` owned by this thread, released here once.
pub(super) unsafe fn take_drop(drop: HDROP) -> Option<PathBuf> {
    let named = read_dropped_file(drop);
    DragFinish(drop);

    let path = named?;
    if !the_pin_can_show(&path) {
        if pin_trace::asked() {
            note_pin_trace!(
                "drop names a file no kind previews, left alone: {}",
                plain_path(&path)
            );
        }
        return None;
    }

    if pin_trace::asked() {
        note_pin_trace!("drop names {}", plain_path(&path));
    }
    Some(path)
}

/// Whether a drop's file is one a pin can show, asked by name only.
///
/// CONTRACT: same `formats::routing` claim order the pick plan routes through (`Asked::Name`
/// here); `true` means a kind claims the name. `pin_update_plan` can still refuse (same file
/// on screen, disabled kind, missing engine) or answer `Awaiting`.
/// GOTCHA: `crate::formats::routing::kind_of_name` matches names only (`Asked::Name`), unlike
/// `kind_of` which opens the file to settle the two extensions the video and text lists share
/// (`ts`/`mts`: `crate::formats::video_formats::matches_any_video_list` -> `looks_like_mpegts`).
/// This runs on the UI thread that draws and pumps the pin window, so a slow share, cloud
/// placeholder or huge `.ts` must not block it. No content is opened or read; still stats via
/// `path.is_file()` and `crate::formats::audio_formats::probed_audio_only(path)`
/// (`crate::formats::head::key` -> `fs::metadata`) in `claim_video`/`claim_audio`;
/// `config.excludes` is checked by `kind_of_name`, and a poisoned `CONFIG` lock answers `false`.
/// XREF: `crate::formats::routing::{kind_of_name, Asked::Name}`.
pub(super) fn the_pin_can_show(path: &Path) -> bool {
    if !path.is_file() {
        // A folder: the listing is the answer to a folder drop, not this window.
        return false;
    }

    CONFIG
        .lock()
        .ok()
        .map(|config| crate::formats::routing::kind_of_name(path, &config).is_some())
        .unwrap_or(false)
}

/// First entry of one drop list, or `None` when the list names no file.
///
/// CONTRACT: only entry 0 is read; later entries are never queried. A folder or unclaimed
/// first entry can be returned here and is refused by `take_drop` (`the_pin_can_show`).
/// GOTCHA: two `DragQueryFileW` calls: first returns the name length in UTF-16 units (no
/// buffer), second fills `length + 1` units; truncating to `length` drops the trailing NUL.
/// `0` (no first entry / failed query) and `u32::MAX` (sentinel guard, never a real length)
/// return `None` before allocating.
/// SAFETY: `drop` is a valid `WM_DROPFILES` `HDROP`; not released here (`take_drop` calls
/// `DragFinish`).
unsafe fn read_dropped_file(drop: HDROP) -> Option<PathBuf> {
    let length = DragQueryFileW(drop, 0, None);
    // `0` = empty list or failed query; `u32::MAX` = sentinel that would make the buffer
    // allocation absurd. Neither is a name; return `None` before allocating.
    if length == 0 || length == u32::MAX {
        return None;
    }

    let mut units = vec![0u16; length as usize + 1];
    if DragQueryFileW(drop, 0, Some(&mut units)) == 0 {
        return None;
    }

    // Keep the counted name only: the buffer is one unit longer, its last unit the NUL that
    // ends the name.
    units.truncate(length as usize);
    let path = PathBuf::from(OsString::from_wide(&units));

    (!path.as_os_str().is_empty()).then_some(path)
}

/// Tell the Shell this window accepts dropped files; idempotent.
///
/// ORDER: called on both create and reuse paths for the real pin window
/// (`src/ui/preview_window/pin_real_window.rs::real_pin_window_at`) and the collapsed bubble
/// (`src/ui/preview_window/pin_bubble.rs::pin_bubble_window`), so a reused window that predates
/// the call is told again. Both windows' procedures answer `WM_DROPFILES`
/// (`src/ui/preview_window/window_proc.rs` while `pinned()`, `pin_bubble_proc` for the bubble). A
/// window that never calls `DragAcceptFiles` gets no drop: the Shell refuses it with no cursor
/// change, no `WM_DROPFILES`, and the drop goes to the window behind.
/// SAFETY: `hwnd` is this thread's window (null handles are ignored).
pub(super) unsafe fn take_files_dropped_on(hwnd: HWND) {
    // Null handle: not a window the Shell can be told about (test stand-in road).
    if hwnd.0.is_null() {
        return;
    }

    DragAcceptFiles(hwnd, true);

    // Elevated runs lose cross-integrity drops without this; see the callee's note.
    take_files_dropped_even_when_elevated(hwnd);
}

/// Allow an elevated window to receive `WM_DROPFILES` across UIPI.
///
/// GOTCHA: the Shell posts `WM_DROPFILES` to the window under the pointer; UIPI filters
/// messages from a lower integrity level to a higher one, so an elevated pin shows the
/// no-entry cursor and never receives a drop. `ChangeWindowMessageFilterEx(hwnd, WM_DROPFILES,
/// MSGFLT_ALLOW, None)` re-allows only that message, not a whole filter. Unelevated runs skip
/// the call (`crate::app::elevation::is_elevated`).
/// SAFETY: `hwnd` is this thread's own live window; message and filter action are platform
/// constants.
pub(super) unsafe fn take_files_dropped_even_when_elevated(hwnd: HWND) {
    if hwnd.0.is_null() || !crate::app::elevation::is_elevated() {
        return;
    }

    // SAFETY: live window of this thread; message and filter action are platform constants.
    let _ = ChangeWindowMessageFilterEx(hwnd, WM_DROPFILES, MSGFLT_ALLOW, None);
}
